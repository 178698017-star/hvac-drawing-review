# -*- coding: utf-8 -*-
"""生成「图纸会审_补充问题清单」xlsx（3 sheet，与用户确认的成品结构一致）。

用法:
    python make_supplement_xlsx.py --items-json <清单.json> --out <补充问题清单.xlsx>
                                   [--title 补充问题清单] [--project 工程名]
sheet1 补充问题清单 / sheet2 证据与核实说明 / sheet3 样式模板与口径
依赖: openpyxl
"""
import argparse
import json
import sys
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("缺少依赖: python -m pip install openpyxl")

TEMPLATES = [
    ("T1", "标注缺失·规格/尺寸/型号/标高/位置", "[部位/设备] 图纸未标注 [规格/尺寸/型号/标高]，是否需补充？"),
    ("T2", "两图/两版本不一致", "[图A] 标注 X，[图B] 标注 Y，两者不一致，现场按何 [管径/尺寸/版本] 施工？"),
    ("T3", "一图有、另一图无", "[部位]，[图A] 中有 [设备/管]，[图B] 中无，是否需安装/接入？"),
    ("T4", "阀件/附件/装置缺失", "[图] 中 [设备/管道] 未设 [阀/表/装置]，是否需增设？"),
    ("T5", "风阀/防火阀/调节阀", "[部位] 的 [风口/风管] 处是否需设置 [防火阀/调节阀]？图纸未标注"),
    ("T6", "冷凝水", "[设备] 冷凝水管 [接至何处/是否明配/图纸缺失]，需明确"),
    ("T7", "多联机深化边界", "[多联机内容] 是否由厂家深化后经设计确认？[图] 未标注 [X]，需补全图纸"),
    ("T8", "现场条件/施工可行性", "[部位] 现场 [条件]，是否需 [调整/增设]？"),
]
DISCIPLINE = [
    "点位级：必带部位（区/楼层标高/轴线/管井/机房/设备编号）与图上原值",
    "一条只说一个点；疑问式收尾；图号尽量定位到单张",
    "新增问题的「图纸修订意见」一律留空，待设计回复",
    "文字提取 0 命中 ≠ 图上没标：须回 DXF 原文逐字核实（含 MTEXT 格式码、块定义）",
    "外部参照重复绑定按「是否出现」去重，不按次数",
    "区分事实与推测：用「是否需…/请明确」，不用「设计错误/漏项」定性",
    "读不到的说明正文如实交底，不得据此编造条文",
    "超范围项（地暖/防排烟/装饰/合同界面）单独标注，由用户决定取舍",
]


def head(ws, row, values, fill="DDEBF7"):
    for c, v in enumerate(values, 1):
        cell = ws.cell(row, c, v)
        cell.font = Font(bold=True, size=10)
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def load_items(path):
    d = json.loads(Path(path).read_text(encoding="utf-8"))
    raw = d["条目"] if isinstance(d, dict) and "条目" in d else (d if isinstance(d, list) else [])
    return [{"no": int(x.get("no", i)),
             "problem": str(x.get("problem", x.get("q", ""))),
             "dwg": str(x.get("dwg", "")), "fix": str(x.get("fix", "")),
             "cat": str(x.get("cat", "")), "tpl": str(x.get("tpl", "")),
             "src": str(x.get("src", "")), "evidence": str(x.get("evidence", ""))}
            for i, x in enumerate(raw, 1)]


def main():
    ap = argparse.ArgumentParser(description="生成补充问题清单 xlsx")
    ap.add_argument("--items-json", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--title", default="图纸会审补充问题清单")
    ap.add_argument("--project", default="")
    args = ap.parse_args()
    items = load_items(args.items_json)
    if not items:
        sys.exit("清单为空")

    wb = Workbook()
    ws = wb.active
    ws.title = "补充问题清单"
    ws["A1"] = args.title + ("（%s）" % args.project if args.project else "")
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = "按苏 KT2.1.1 四列格式，序号续接样表末条；修订意见留空待设计回复。"
    ws["A2"].font = Font(size=9, color="666666")
    head(ws, 3, ["序号", "提出的图纸问题", "图号", "图纸修订意见"])
    for r, it in enumerate(items, 4):
        ws.cell(r, 1, it["no"])
        ws.cell(r, 2, it["problem"])
        ws.cell(r, 3, it["dwg"])
        ws.cell(r, 4, it["fix"])
        for c in range(1, 5):
            ws.cell(r, c).alignment = Alignment(vertical="top", wrap_text=True)
    for col, w in {"A": 8, "B": 82, "C": 30, "D": 34}.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("证据与核实说明")
    head(ws2, 1, ["序号", "分类", "模板", "来源标记", "证据原文/核实方式"])
    for r, it in enumerate(items, 2):
        for c, v in enumerate([it["no"], it["cat"], it["tpl"], it["src"], it["evidence"]], 1):
            ws2.cell(r, c, v).alignment = Alignment(vertical="top", wrap_text=True)
    for col, w in {"A": 8, "B": 16, "C": 20, "D": 18, "E": 96}.items():
        ws2.column_dimensions[col].width = w
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("样式模板与口径")
    head(ws3, 1, ["编号", "类型", "句式骨架"])
    for r, t in enumerate(TEMPLATES, 2):
        for c, v in enumerate(t, 1):
            ws3.cell(r, c, v).alignment = Alignment(vertical="top", wrap_text=True)
    start = len(TEMPLATES) + 3
    head(ws3, start, ["#", "核实纪律", ""], fill="FCE4D6")
    for i, line in enumerate(DISCIPLINE, 1):
        ws3.cell(start + i, 1, i)
        ws3.cell(start + i, 2, line).alignment = Alignment(vertical="top", wrap_text=True)
    for col, w in {"A": 8, "B": 36, "C": 88}.items():
        ws3.column_dimensions[col].width = w

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    print("写出 %s | 条目 %d 条（序号 %d~%d）| 3 sheet" % (
        out, len(items), items[0]["no"], items[-1]["no"]))


if __name__ == "__main__":
    main()
