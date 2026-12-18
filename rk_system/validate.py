# -*- coding: utf-8 -*-
"""生成卡的校验：必填、枚举、国标分类、金额勾稽、日期类型、项目代码。"""
import datetime
import re

from openpyxl import load_workbook

from .templates import ENUM, card_template, gb_codes


def validate_card(path, sheet_name=None, template_path=None):
    info = card_template(template_path, sheet_name)
    columns, required = info["columns"], info["required"]
    gb = gb_codes()
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb.worksheets[0]
    issues, n = [], 0
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if all(v in (None, "") for v in r):
            continue
        n += 1
        d = {c: (r[j] if j < len(r) else None) for j, c in enumerate(columns)}
        for k in required:
            if d.get(k) in (None, ""):
                issues.append((i, "必填为空", f"「{k}」为空"))
        for k, allowed in ENUM.items():
            v = d.get(k)
            if v not in (None, "") and str(v).strip() not in allowed:
                issues.append((i, "枚举不合规", f"「{k}」={v!r}"))
        cls = d.get("资产分类")
        if cls not in (None, ""):
            m = re.match(r"^\s*([A-Za-z0-9]+)\s*-\s*(.+?)\s*$", str(cls))
            if not m:
                issues.append((i, "分类格式错", f"{cls!r} 应为 代码-名称"))
            else:
                code, name = m.groups()
                g = gb.get(code)
                if g is None:
                    issues.append((i, "分类代码不在国标", str(cls)))
                elif g[0] != name:
                    issues.append((i, "分类名称与国标不一致", f"{cls}（国标 {code}-{g[0]}）"))
                elif g[1] != "√":
                    issues.append((i, "分类非末级", str(cls)))
        o, f_, n_ = d.get("资产原值（元）"), d.get("财政拨款（元）"), d.get("非财政拨款（元）")
        if all(isinstance(x, (int, float)) for x in (o, f_, n_)) and abs(o - f_ - n_) > 0.011:
            issues.append((i, "金额勾稽", f"原值={o} ≠ 财政={f_}+非财政={n_}"))
        for k in ("取得日期", "投入使用日期"):
            v = d.get(k)
            if v not in (None, "") and not isinstance(v, (datetime.datetime, datetime.date)):
                issues.append((i, "日期非日期类型", f"「{k}」={v!r}"))
        pc = d.get("项目代码")
        if pc not in (None, ""):
            s = str(pc).strip()
            if s.endswith(".0"):
                s = s[:-2]
            if not (s == "4403" or re.fullmatch(r"\d{21}", s)):
                issues.append((i, "项目代码位数异常", s))
    wb.close()
    return {"rows": n, "issues": issues}
