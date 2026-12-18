# -*- coding: utf-8 -*-
"""从国标2022版分类文件生成《资产分类清单.xlsx》：
- 全部末级分类（2478 条）
- 设备及家具常用（A02 通用设备 + A05 家具和用具，1586 条）
"""
import os
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..")))

from openpyxl import load_workbook
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from rk_system import config

HERE = os.path.dirname(os.path.abspath(__file__))
DOCS = os.path.join(os.path.dirname(HERE), "docs")
SOURCE = config.GB_CODE_FILE
OUT = os.path.join(DOCS, "资产分类清单.xlsx")

BORDER = Border(*[Side(style="thin", color="BFBFBF")] * 4)


def style(ws, widths, wrap_cols=()):
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    for cell in ws[1]:
        cell.font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E79")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name="微软雅黑", size=9.5)
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=(cell.column in wrap_cols))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.showGridLines = False
    ws.row_dimensions[1].height = 28


def main():
    wb0 = load_workbook(SOURCE, read_only=True, data_only=True)
    ws0 = wb0["固定资产"]
    all_rows = [list(r) for r in ws0.iter_rows(min_row=2, values_only=True)]
    wb0.close()
    by_code = {str(r[0]).strip(): r for r in all_rows if r[0]}

    def path(code):
        parts, cur = [], code
        seen = set()
        while cur and cur in by_code and cur not in seen:
            seen.add(cur)
            parts.append(str(by_code[cur][1] or "").strip())
            cur = str(by_code[cur][2] or "").strip()
        return " > ".join(reversed(parts))

    leaves = [r for r in all_rows if str(r[4]).strip() == "√"]
    full = []
    for r in leaves:
        code, name = str(r[0]).strip(), str(r[1]).strip()
        full.append((f"{code}-{name}", code, name, path(code), r[5] or "", r[6] or ""))
    common = [x for x in full if x[1].startswith(("A02", "A05"))]

    wb = Workbook()
    ws = wb.active
    ws.title = "全部末级分类"
    ws.append(["资产分类（代码-名称）", "分类编码", "分类名称", "分类路径", "计量单位", "说明"])
    for row in full:
        ws.append(list(row))
    style(ws, [38, 16, 30, 50, 12, 50], wrap_cols=(1, 4, 6))

    ws2 = wb.create_sheet("设备及家具常用")
    ws2.append(["资产分类（代码-名称）", "分类编码", "分类名称", "分类路径", "计量单位", "说明"])
    for row in common:
        ws2.append(list(row))
    style(ws2, [38, 16, 30, 50, 12, 50], wrap_cols=(1, 4, 6))

    ws3 = wb.create_sheet("使用说明")
    notes = [
        ["项目", "说明"],
        ["来源", "《固定资产等资产基础分类与代码（国标2022版).xlsx》的“固定资产”工作表"],
        ["列表范围", f"仅末级分类（叶子节点 √）：全部 {len(full)} 条；其中设备及家具常用（A02/A05）{len(common)} 条"],
        ["资产分类格式", "编码-名称，例如：A05020199-其他厨卫用具；必须使用末级分类"],
        ["信息卡模板里是否有下拉", "财政下发的《4_设备及家具资产信息卡（经常）.xlsx》中，资产分类列没有下拉验证，需要手填或用本清单查询；其它枚举列（政府会计科目、取得方式等）有下拉"],
        ["系统怎么用", "输入表自带国标分类列时优先使用；没有时按名称知识库/分节知识库判定；仍判定不了会进入待补全清单"],
        ["注意", "不要填写 A02000000-设备 这类汇总/非末级分类；不要改分类名称"],
    ]
    for r in notes:
        ws3.append(r)
    style(ws3, [22, 100], wrap_cols=(2,))
    for row in ws3.iter_rows(min_row=2):
        row[0].font = Font(name="微软雅黑", size=9.5, bold=True)

    wb.save(OUT)
    print("saved", OUT, "full", len(full), "common", len(common))


if __name__ == "__main__":
    main()
