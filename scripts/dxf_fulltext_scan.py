# -*- coding: utf-8 -*-
"""DXF 三层文字提取（第 2 层全量组码 + 第 3 层全文扫描）。

用法:
    python dxf_fulltext_scan.py --dxf-dir <dxf目录> --out-dir <工作区>
                                [--ids-json <设备编号全集.json>] [--max-line 400]
产物:
    <工作区>/texts2/<name>.json   全量组码文字（ENTITIES + BLOCKS，含坐标/图层）
    <工作区>/raw_text/<name>.txt  DXF 原始文本去格式码后的有效行（兜底检索用）
    <工作区>/raw_hits.json       给定 ids 时，按设备编号汇总的命中原文
说明: ezdxf 只遍历 layouts 会漏 BLOCKS 段约 95% 文字；组码提取又会漏
      MTEXT 格式码内的标注（{\\W0.8;DK-F1-1\\PL=40000m3/h}）。本脚本两层都做。
"""
import argparse
import json
import re
from collections import defaultdict
from pathlib import Path

TEXT_ENT = {"TEXT", "MTEXT", "ATTRIB", "ATTDEF"}
FMT = re.compile(r"\\[A-Za-z][^;\\]*;")


def clean(s):
    s = FMT.sub(" ", s)
    s = s.replace("\\P", " ").replace("\\~", " ").replace("{", " ").replace("}", " ")
    return re.sub(r"\s+", " ", s).strip()


def pairs(f):
    it = iter(f)
    for code in it:
        yield code.strip(), next(it, "").rstrip("\r\n")


def parse_groups(path):
    items = []
    section = None
    entity = None
    cur = {}
    with open(path, encoding="utf-8", errors="ignore") as f:
        for code, val in pairs(f):
            if code == "0":
                if entity in TEXT_ENT and cur.get("parts"):
                    t = "".join(cur["parts"]).strip()
                    if t:
                        items.append({"etype": entity, "layer": cur.get("layer", ""),
                                      "x": cur.get("x"), "y": cur.get("y"), "t": t})
                entity = val.strip()
                cur = {}
                if entity == "ENDSEC":
                    section = None
            elif code == "2" and entity == "SECTION":
                section = val.strip()
            elif entity == "SECTION":
                continue
            elif section in ("ENTITIES", "BLOCKS"):
                if code == "8":
                    cur["layer"] = val.strip()
                elif code == "10":
                    try:
                        cur["x"] = round(float(val), 1)
                    except ValueError:
                        pass
                elif code == "20":
                    try:
                        cur["y"] = round(float(val), 1)
                    except ValueError:
                        pass
                elif code in ("1", "3") and entity in TEXT_ENT:
                    cur.setdefault("parts", []).append(val)
    return items


def expand_id(s):
    out = {s}
    m = re.match(r"^(.*?)(\d+)\s*[~～]\s*(\d+)$", s)
    if m:
        pre, a, b = m.group(1), int(m.group(2)), int(m.group(3))
        if 0 < b - a < 20:
            for n in range(a, b + 1):
                out.add(pre + str(n))
    m = re.match(r"^(.*?)(\d+)\s*,\s*(\d+)$", s)
    if m:
        pre, a, b = m.group(1), int(m.group(2)), int(m.group(3))
        out.update({pre + str(a), pre + str(b)})
    if "(" in s or "（" in s:
        out.add(re.sub(r"[()（）]", "", s))
    return out


def main():
    ap = argparse.ArgumentParser(description="DXF 全量组码文字 + 全文扫描")
    ap.add_argument("--dxf-dir", required=True)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--ids-json")
    ap.add_argument("--max-line", type=int, default=400)
    args = ap.parse_args()

    dxf_dir, root = Path(args.dxf_dir), Path(args.out_dir)
    t2, rt = root / "texts2", root / "raw_text"
    t2.mkdir(parents=True, exist_ok=True)
    rt.mkdir(parents=True, exist_ok=True)

    forms = []
    if args.ids_json:
        ids = json.loads(Path(args.ids_json).read_text(encoding="utf-8"))
        if isinstance(ids, dict):
            ids = list(ids.keys())
        f2i = defaultdict(set)
        for i in ids:
            for f in expand_id(str(i)):
                if len(f) >= 3:
                    f2i[f].add(str(i))
        forms = sorted(f2i, key=len, reverse=True)
        big = re.compile(r"(?<![A-Za-z0-9\-~])(?:" + "|".join(re.escape(f) for f in forms) + r")(?![A-Za-z0-9\-~])")
    else:
        f2i, big = {}, None

    raw_hits = defaultdict(lambda: defaultdict(set))
    files = sorted(dxf_dir.glob("*.dxf"))
    print("待处理 DXF:", len(files))
    for p in files:
        items = parse_groups(p)
        (t2 / (p.stem + ".json")).write_text(
            json.dumps(items, ensure_ascii=False), encoding="utf-8")

        seen, lines = set(), []
        with open(p, encoding="utf-8", errors="ignore") as f:
            for line in f:
                s = clean(line)
                if len(s) <= 1 or len(s) > args.max_line or s in seen:
                    continue
                seen.add(s)
                lines.append(s)
                if big:
                    for f_ in big.findall(s):
                        for i in f2i.get(f_, ()):
                            raw_hits[p.stem][i].add(s[:220])
        (rt / (p.stem + ".txt")).write_text("\n".join(lines), encoding="utf-8")
        print("  %-18s 组码文字 %6d 条 / 全文有效行 %6d 条" % (p.stem, len(items), len(lines)))

    if big:
        out = {d: {i: sorted(v) for i, v in dm.items()} for d, dm in raw_hits.items()}
        (root / "raw_hits.json").write_text(
            json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
        print("已写 raw_hits.json，命中图纸 %d 张" % len(out))
    print("完成。注意：任何「图上未标注」结论都必须回 raw_text/ 或 DXF 原文逐字核实。")


if __name__ == "__main__":
    main()
