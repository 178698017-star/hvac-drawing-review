# -*- coding: utf-8 -*-
"""批量 DWG -> ASCII DXF（本机 AutoCAD accoreconsole）。

用法:
    python dwg_batch_to_dxf.py --src-dir <图纸目录> --out-dir <工作区>
                               [--acc <accoreconsole.exe>] [--workers 3]
中文源文件名统一复制成 ASCII 名（dwg_001...），映射写入 <工作区>/dwg_name_map.json。
产物: <工作区>/input/*.dwg, dxf/*.dxf, scr/*.scr, logs/*.log
"""
import argparse
import json
import shutil
import subprocess
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

SCR_TMPL = """(setvar "CMDECHO" 0) (setvar "FILEDIA" 0)
_.DXFOUT
{out}
16
_.QUIT
_Y
"""

DEFAULT_ACC = r"C:\Program Files\Autodesk\AutoCAD 2022\accoreconsole.exe"


def convert_one(name, inp, out, scr, log, acc):
    t0 = time.time()
    scr.write_text(SCR_TMPL.format(out=str(out).replace("\\", "/")), encoding="ascii")
    try:
        p = subprocess.run([acc, "/i", str(inp), "/s", str(scr)],
                           capture_output=True, timeout=300)
        (log.write_bytes(p.stdout + b"\n" + p.stderr))
        ok = out.exists() and out.stat().st_size > 1024
        return {"name": name, "ok": ok, "bytes": out.stat().st_size if ok else 0,
                "sec": round(time.time() - t0, 1),
                "err": "" if ok else (p.stdout[-300:] + p.stderr[-300:]).decode("utf-8", "ignore")}
    except Exception as exc:
        return {"name": name, "ok": False, "bytes": 0,
                "sec": round(time.time() - t0, 1), "err": repr(exc)}


def main():
    ap = argparse.ArgumentParser(description="DWG 批量转 ASCII DXF")
    ap.add_argument("--src-dir", required=True)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--acc", default=DEFAULT_ACC)
    ap.add_argument("--workers", type=int, default=3)
    args = ap.parse_args()

    src_dir, root = Path(args.src_dir), Path(args.out_dir)
    if not Path(args.acc).exists():
        sys.exit("找不到 accoreconsole: %s" % args.acc)
    dirs = {k: root / k for k in ("input", "dxf", "scr", "logs")}
    for d in dirs.values():
        d.mkdir(parents=True, exist_ok=True)

    files = sorted([p for p in src_dir.iterdir() if p.suffix.lower() == ".dwg"])
    if not files:
        sys.exit("源目录没有 DWG: %s" % src_dir)

    mapping = {}
    jobs = []
    for idx, p in enumerate(files, 1):
        name = "dwg_%03d" % idx
        inp = dirs["input"] / (name + ".dwg")
        shutil.copy2(p, inp)
        mapping[name] = {"source": p.name, "dxf": name + ".dxf", "path": str(p)}
        jobs.append((name, inp, dirs["dxf"] / (name + ".dxf"),
                     dirs["scr"] / (name + ".scr"), dirs["logs"] / (name + ".log")))
    (root / "dwg_name_map.json").write_text(
        json.dumps(mapping, ensure_ascii=False, indent=2), encoding="utf-8")

    results = []
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        futs = {pool.submit(convert_one, *j, args.acc): j[0] for j in jobs}
        for f in as_completed(futs):
            r = f.result()
            results.append(r)
            print("  %-10s %-5s %8d B %5.1fs %s" % (
                r["name"], "OK" if r["ok"] else "FAIL", r["bytes"], r["sec"], r["err"][:100]))

    ok = sum(1 for r in results if r["ok"])
    print("完成 %d/%d  映射表: %s" % (ok, len(results), root / "dwg_name_map.json"))
    (root / "convert_report.json").write_text(
        json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
    if ok != len(results):
        sys.exit(1)


if __name__ == "__main__":
    main()
