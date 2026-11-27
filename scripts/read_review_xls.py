# -*- coding: utf-8 -*-
"""读取苏 KT2.1.1「图纸会审记录」.xls：表头、明细条目、合并区、内嵌图片检测。

用法:
    python read_review_xls.py <表.xls> [--out-json out.json] [--out-md out.md]
                              [--detail-start 12] [--detail-end 68]
只读，不修改任何文件。依赖: xlrd==2.0.1, olefile(可选)
"""
import argparse
import json
import sys
import os
from pathlib import Path

try:
    import xlrd
except ImportError:
    sys.exit("缺少依赖: python -m pip install xlrd==2.0.1")

COL_SEQ, COL_Q, COL_DWG, COL_FIX = 1, 3, 15, 19


def detect_images(path):
    """检测 WPS 单元格图片等内嵌流；有图时禁止用 xlutils 重建。"""
    try:
        import olefile
    except ImportError:
        if os.environ.get("EXTRA_PYLIBS"):
            sys.path.insert(0, os.environ["EXTRA_PYLIBS"])
        try:
            import olefile
        except ImportError:
            olefile = None
    if olefile is not None:
        try:
            ole = olefile.OleFileIO(path)
            names = ["/".join(s) for s in ole.listdir()]
            ole.close()
            keys = ("image", "picture", "mbd", "etcell", "ole", "\x05")
            hits = [n for n in names if any(k in n.lower() for k in keys)]
            return {"checked": True, "method": "olefile", "stream_count": len(names),
                    "image_streams": hits[:20], "has_embedded_images": bool(hits)}
        except Exception as exc:
            return {"checked": False, "reason": repr(exc)}
    # 兜底：复合文档目录项是 UTF-16LE 名称，直接扫字节找图片流
    raw = Path(path).read_bytes()
    probes = [k.encode("utf-16le") for k in ("Image", "Picture", "MBD", "ETCell")]
    hits = [k for k in ("Image", "Picture", "MBD", "ETCell")
            if k.encode("utf-16le") in raw]
    return {"checked": True, "method": "bytescan", "stream_count": None,
            "image_streams": hits, "has_embedded_images": bool(hits)}


def main():
    ap = argparse.ArgumentParser(description="读取图纸会审记录 .xls（苏 KT2.1.1）")
    ap.add_argument("xls")
    ap.add_argument("--out-json")
    ap.add_argument("--out-md")
    ap.add_argument("--detail-start", type=int, default=12)
    ap.add_argument("--detail-end", type=int, default=68)
    args = ap.parse_args()

    src = Path(args.xls)
    if not src.exists():
        sys.exit("文件不存在: %s" % src)
    head = src.read_bytes()[:8]
    if head[:2] == b"PK":
        sys.exit("该文件是 xlsx 内容却用 .xls 扩展名，请先用真 BIFF 模板重建")

    bk = xlrd.open_workbook(str(src), formatting_info=True)
    sh = bk.sheet_by_index(0)

    header = []
    for r in range(1, min(11, sh.nrows)):
        vals = []
        for c in range(min(sh.ncols, 38)):
            v = sh.cell_value(r, c)
            if str(v).strip():
                vals.append("%s%d=%s" % (xlrd.colname(c), r + 1, str(v).strip()[:60]))
        if vals:
            header.append(" | ".join(vals))

    items = []
    for r in range(args.detail_start - 1, min(args.detail_end, sh.nrows)):
        q = sh.cell_value(r, COL_Q)
        if str(q).strip():
            items.append({
                "row": r + 1,
                "no": sh.cell_value(r, COL_SEQ),
                "problem": str(q).strip(),
                "dwg": str(sh.cell_value(r, COL_DWG)).strip(),
                "fix": str(sh.cell_value(r, COL_FIX)).strip(),
            })

    info = {
        "source": str(src),
        "sheets": bk.sheet_names(),
        "rows": sh.nrows, "cols": sh.ncols,
        "merged_cells": len(sh.merged_cells),
        "header": header,
        "items": items,
        "item_count": len(items),
        "with_dwg": sum(1 for x in items if x["dwg"]),
        "with_fix": sum(1 for x in items if x["fix"]),
        "images": detect_images(str(src)),
    }

    print("sheet=%s 行=%d 列=%d 合并区=%d 已填=%d 有图号=%d 有答复=%d" % (
        info["sheets"], sh.nrows, sh.ncols, info["merged_cells"],
        len(items), info["with_dwg"], info["with_fix"]))
    print("图片检测:", info["images"])
    print("表头区:")
    for line in header:
        print("  ", line[:220])
    print("明细:")
    for x in items:
        print("  %-4s | %-56s | %-20s | %s" % (
            x["no"], x["problem"][:56].replace("\n", "/"),
            x["dwg"][:20].replace("\n", "/"), x["fix"][:36].replace("\n", "/")))

    if args.out_json:
        Path(args.out_json).write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding="utf-8")
        print("已写", args.out_json)
    if args.out_md:
        md = ["# 图纸会审记录逐条读取结果", "", "来源: %s" % src, "",
              "sheet=%s 合并区=%d 已填=%d 条" % (info["sheets"], info["merged_cells"], len(items)),
              "", "| 序号 | 提出的图纸问题 | 图号 | 图纸修订意见 |", "|---|---|---|---|"]
        for x in items:
            md.append("| %s | %s | %s | %s |" % (
                x["no"], x["problem"].replace("\n", "／").replace("|", "\\|"),
                x["dwg"].replace("\n", "／"), x["fix"].replace("\n", "／")))
        Path(args.out_md).write_text("\n".join(md), encoding="utf-8")
        print("已写", args.out_md)


if __name__ == "__main__":
    main()
