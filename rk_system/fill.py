# -*- coding: utf-8 -*-
"""复制原模板并写入数据行，保留样式、公式、下拉验证（范围扩展到数据行）。"""
import datetime
import re
import shutil
from copy import copy

from openpyxl import load_workbook

from . import config
from .templates import card_template


def _extend_dv(ws, last_row):
    for dv in ws.data_validations.dataValidation:
        new_ranges, changed = [], False
        for rng in str(dv.sqref).split():
            m = re.fullmatch(r"([A-Z]+)2:[A-Z]+(\d+)", rng)
            if m and int(m.group(2)) < last_row:
                new_ranges.append(f"{m.group(1)}2:{m.group(1)}{last_row}")
                changed = True
            else:
                new_ranges.append(rng)
        if changed:
            dv.sqref = " ".join(new_ranges)


def fill_card(out_path, rows, template_path=None, sheet_name=None):
    """rows: list[dict]，键为模板列名。返回写入行数。"""
    info = card_template(template_path, sheet_name)
    template_path = template_path or config.DEVICE_CARD_TEMPLATE
    sheet_name = sheet_name or config.DEVICE_CARD_SHEET
    columns = info["columns"]
    shutil.copyfile(template_path, out_path)
    wb = load_workbook(out_path)
    ws = wb[sheet_name]

    # 先记下模板数据行（第 2 行）的单元格样式，写数据时逐格沿用，确保“样式不变”
    tpl_styles = {}
    if ws.max_row >= 2:
        for c in range(1, len(columns) + 1):
            tpl_styles[c] = copy(ws.cell(2, c)._style)
        ws.delete_rows(2, ws.max_row - 1)
    r = 2
    for row in rows:
        for c, col in enumerate(columns, start=1):
            cell = ws.cell(r, c)
            if c in tpl_styles:
                cell._style = copy(tpl_styles[c])
            v = row.get(col)
            if v in (None, ""):
                continue
            if isinstance(v, datetime.date):
                cell.value = datetime.datetime(v.year, v.month, v.day)
                cell.number_format = "yyyy-mm-dd"
            else:
                cell.value = v
        r += 1
    _extend_dv(ws, max(r - 1, 2))
    wb.save(out_path)
    return r - 2
