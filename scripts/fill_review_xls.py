# -*- coding: utf-8 -*-
"""把会审问题清单注入苏 KT2.1.1 空白表式，输出真 BIFF .xls 并回读校验。

v1.2 升级（某机电项目实测）：
  - 改用 XLWTWriter 取 w.style_list，与 xlrd 的 cell_xf_index 一一对应，
    写入单元格保真字体/对齐/边框；修复旧版 xlutils.copy.copy() 拿不到样式、
    写入退回默认格式的问题。
  - 支持自动分页：单页 57 个序号位（第 12~68 行），超出续「第2页/第3页…」，
    并填模板第 4 行「第 X 页 共 Y 页」两个合并填写区；每页 284 合并格保真。
  - 覆盖开关设在 Worksheet._cell_overwrite_ok（xlwt 实际检查位置）。

用法:
    python fill_review_xls.py --template <空白表式.xls> --items-json <清单.json>
                              --out <整理稿.xls> [--project-name 工程名]
                              [--per-page 57] [--detail-end 68] [--allow-image-loss]
清单 JSON 支持 {"条目":[{no,problem,dwg,fix,...}]} 或纯数组；字段 problem/q、dwg、fix 兼容。
依赖: xlrd==2.0.1 xlutils xlwt olefile(可选)
"""
import argparse
import json
import sys
import os
from pathlib import Path

import xlrd
from xlutils.filter import process, XLRDReader, XLWTWriter

COL_SEQ, COL_Q, COL_DWG, COL_FIX = 1, 3, 15, 19
COL_NAME, ROW_NAME = 6, 4                     # G5（B5 是「工程名称」标签，不可覆盖）
ROW_PAGE, COL_PAGE_NO, COL_PAGE_TOTAL = 3, 27, 31
R0_FIRST = 11                                # 序号1 -> r0=11 -> 第12行


def has_images(path):
    """含内嵌图片时禁止用 xlwt 重建（会丢图）。"""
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
            names = ["/".join(s).lower() for s in ole.listdir()]
            ole.close()
            return any(any(k in n for k in ("image", "picture", "mbd", "etcell", "\x05"))
                       for n in names)
        except Exception:
            pass
    raw = Path(path).read_bytes()
    return any(k.encode("utf-16le") in raw for k in ("Image", "Picture", "MBD", "ETCell"))


def load_items(path):
    d = json.loads(Path(path).read_text(encoding="utf-8"))
    raw = d["条目"] if isinstance(d, dict) and "条目" in d else (d if isinstance(d, list) else [])
    items = []
    for idx, it in enumerate(raw, 1):
        items.append({
            "no": int(it.get("no", idx)),
            "problem": str(it.get("problem", it.get("q", ""))),
            "dwg": str(it.get("dwg", "")),
            "fix": str(it.get("fix", "")),
        })
    return sorted(items, key=lambda x: x["no"])


def main():
    ap = argparse.ArgumentParser(description="生成苏 KT2.1.1 真 BIFF 会审记录（支持自动分页）")
    ap.add_argument("--template", required=True)
    ap.add_argument("--items-json", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--project-name", default="")
    ap.add_argument("--per-page", type=int, default=57)
    ap.add_argument("--detail-end", type=int, default=68)
    ap.add_argument("--allow-image-loss", action="store_true")
    args = ap.parse_args()

    tpl, out = Path(args.template), Path(args.out)
    if not tpl.exists():
        sys.exit("模板不存在: %s" % tpl)
    if tpl.read_bytes()[:2] == b"PK":
        sys.exit("模板是 xlsx 内容，须用真 BIFF .xls 模板")
    if has_images(str(tpl)) and not args.allow_image_loss:
        sys.exit("模板含内嵌图片，xlwt 重建会丢图。改走 WPS COM 在副本上追加，"
                 "或输出补充问题清单 xlsx 由用户粘贴；确需强制重建加 --allow-image-loss")

    items = load_items(args.items_json)
    if not items:
        sys.exit("清单为空")
    if args.per_page > args.detail_end - R0_FIRST:
        sys.exit("--per-page 超出明细区容量")
    total_pages = (len(items) + args.per_page - 1) // args.per_page

    rb = xlrd.open_workbook(str(tpl), formatting_info=True)
    rs = rb.sheet_by_index(0)
    merged_src = len(rs.merged_cells)

    w = XLWTWriter()
    process(XLRDReader(rb, "unknown.xls"), w)
    wb = w.output[0][1]
    styles = w.style_list
    if len(styles) != len(rb.xf_list):
        sys.exit("样式映射数量异常")

    def style_of(r, c):
        try:
            return styles[rs.cell_xf_index(r, c)]
        except Exception:
            return None

    def put(ws, r, c, value):
        st = style_of(r, c)
        if st is not None:
            ws.write(r, c, value, st)
        else:
            ws.write(r, c, value)

    def clone_sheet(name):
        ws = wb.add_sheet(name, cell_overwrite_ok=True)
        ws._cell_overwrite_ok = True
        for (rlo, rhi, clo, chi) in rs.merged_cells:
            st = style_of(rlo, clo)
            val = rs.cell_value(rlo, clo)
            if st is not None:
                ws.write_merge(rlo, rhi - 1, clo, chi - 1, val, st)
            else:
                ws.write_merge(rlo, rhi - 1, clo, chi - 1, val)
        for c, ci in rs.colinfo_map.items():
            ws.col(c).width = ci.width
        for r, ri in rs.rowinfo_map.items():
            ws.row(r).height = ri.height
        return ws

    ws0 = wb.get_sheet(0)
    ws0._cell_overwrite_ok = True
    sheets = [ws0]
    for p in range(2, total_pages + 1):
        sheets.append(clone_sheet("第%d页" % p))

    for pi, ws in enumerate(sheets, 1):
        put(ws, ROW_PAGE, COL_PAGE_NO, pi)
        put(ws, ROW_PAGE, COL_PAGE_TOTAL, total_pages)
        if args.project_name:
            put(ws, ROW_NAME, COL_NAME, args.project_name)
        page_items = items[(pi - 1) * args.per_page: pi * args.per_page]
        for k, it in enumerate(page_items):
            r = R0_FIRST + k
            put(ws, r, COL_SEQ, it["no"])
            put(ws, r, COL_Q, it["problem"])
            put(ws, r, COL_DWG, it["dwg"])
            put(ws, r, COL_FIX, it["fix"])
        for r in range(R0_FIRST + len(page_items), args.detail_end):
            for c in (COL_SEQ, COL_Q, COL_DWG, COL_FIX):
                put(ws, r, c, "")

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))

    # ---------- 独立回读校验 ----------
    vb = xlrd.open_workbook(str(out), formatting_info=True)
    print("写出: %s (%d B, 头=%s)" % (out, out.stat().st_size, out.read_bytes()[:4].hex()))
    print("页数: %d -> %s" % (total_pages, vb.sheet_names()))
    ok_total = 0
    for pi in range(1, total_pages + 1):
        vs = vb.sheet_by_index(pi - 1)
        page_items = items[(pi - 1) * args.per_page: pi * args.per_page]
        ok = 0
        for k, it in enumerate(page_items):
            r = R0_FIRST + k
            good = (str(vs.cell_value(r, COL_Q)).strip() == it["problem"].strip()
                    and str(vs.cell_value(r, COL_DWG)).strip() == it["dwg"].strip()
                    and str(vs.cell_value(r, COL_FIX)).strip() == it["fix"].strip()
                    and str(vs.cell_value(r, COL_SEQ)).strip() not in ("", "0"))
            ok += good
            if not good:
                print("  !! 第%d页 序号 %s 四列不一致" % (pi, it["no"]))
        print("  第%d页(%s): 合并区 %d | B5=%r | 页码 %s/%s | 逐条 %d/%d" % (
            pi, vs.name, len(vs.merged_cells), vs.cell_value(4, 1),
            vs.cell_value(ROW_PAGE, COL_PAGE_NO), vs.cell_value(ROW_PAGE, COL_PAGE_TOTAL),
            ok, len(page_items)))
        if len(vs.merged_cells) != merged_src:
            sys.exit("  !! 第%d页合并区数量异常" % pi)
        ok_total += ok
    print("逐条四列比对合计: %d/%d" % (ok_total, len(items)))
    if ok_total != len(items) or out.read_bytes()[:4].hex() != "d0cf11e0":
        sys.exit(1)
    print("校验通过")


if __name__ == "__main__":
    main()
