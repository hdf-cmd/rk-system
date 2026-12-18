# -*- coding: utf-8 -*-
"""解析客户发来的分类表 / 送货清单 / 入固单 → 资产行 + 项目级信息。

两类输入：
  A. 有表头：第 1 行是表头（可能带换行），按同义词映射列；
  B. 无表头：第 1 行就是数据，按内容类型推断列（序号/名称/规格/单位/数量/单价/总价/…）。
"""
import datetime
import re

from openpyxl import load_workbook

from .convert import ensure_xlsx

SYNONYMS = {
    "name": ["名称", "设备名称", "资产名称", "产品名称", "项目名称", "项目内容", "品名", "货物名称"],
    "spec": ["规格型号", "规格", "型号", "材料及工艺", "工艺及制作明细", "技术参数", "配置"],
    "brand": ["品牌", "厂家", "生产厂家", "制造商"],
    "unit": ["数量计量单位", "计量单位", "单位"],
    "qty": ["入固数量", "采购数量", "数量"],
    "price": ["单价"],
    "total": ["合计金额", "总金额", "总价", "合计", "金额", "价格", "总计"],
    "cls": ["国标分类", "资产分类", "分类编码", "国标编码", "分类", "类别", "设备类"],
    "user": ["使用人"],
    "dept": ["使用部门", "部门"],
    "manager": ["管理人", "管理责任人"],
    "mgmt_dept": ["管理部门"],
    "location": ["存放地点", "存放位置", "位置"],
    "date": ["验收日期", "取得日期", "到货日期", "入库日期", "日期"],
    "note": ["备注"],
    "seq": ["序号"],
}

HEADER_HINTS = ("名称", "单位", "数量", "单价", "规格", "型号", "金额", "总价", "价格")
SECTION_RE = re.compile(r"^\s*\d+\s*[\.、．]\s*(.+)$")
SKIP_NAME_RE = re.compile(r"^(合计|小计|总计|税额|运费|安装费|换款|备注|以下同上)")
GB_RE = re.compile(r"^[A-Za-z]\d{8}\s*-\s*\S+")


def _norm(h):
    if h is None:
        return ""
    return re.sub(r"\s+", "", str(h).replace("\n", "").replace("（", "(").replace("）", ")"))


def _to_num(v):
    if v in (None, ""):
        return None
    if isinstance(v, (int, float)):
        return v
    s = str(v).replace(",", "").replace("¥", "").replace("￥", "").strip()
    try:
        f = float(s)
        return int(f) if f.is_integer() else f
    except ValueError:
        return None


def _to_date(v):
    if v in (None, ""):
        return None
    if isinstance(v, (datetime.datetime, datetime.date)):
        return datetime.date(v.year, v.month, v.day)
    s = str(v).strip()
    m = re.match(r"^(\d{4})[.\-/年](\d{1,2})[.\-/月](\d{1,2})", s)
    if m:
        try:
            return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def _pick(headers, keys):
    """按优先级逐个键：先精确，再包含。"""
    for k in keys:
        kn = _norm(k)
        for i, h in enumerate(headers):
            if h == kn:
                return i
        for i, h in enumerate(headers):
            if kn and kn in h:
                return i
    return None


_HINT_INDEX = None
_TOP_GROUPS = {
    "设备": "A02", "家具和用具": "A05", "房屋和构筑物": "A01",
    "文物和陈列品": "A03", "图书和档案": "A04", "特种动植物": "A06",
    "物资": "A07", "无形资产": "A08", "对外投资": "A09", "受托代理资产": "A10",
}


def _norm_hint(v):
    return re.sub(r"\s+", "", str(v or ""))


def _norm_group(v):
    s = _norm_hint(v)
    if s.endswith("类"):
        s = s[:-1]
    return re.sub(r"[和及与]", "", s)


def _hint_index():
    """国标末级分类名称索引 + 一级大类（设备类/家具用具类等）索引。"""
    global _HINT_INDEX
    if _HINT_INDEX is not None:
        return _HINT_INDEX
    from .templates import gb_codes
    gb = gb_codes()
    leaf_codes = {}
    code_name = {}
    for code, (name, leaf, unit) in gb.items():
        code_name[code] = name
        if leaf == "√":
            key = _norm_hint(name)
            leaf_codes.setdefault(key, []).append(code)
    # 重名末级分类（如“文具”“票据”）不做自动提示，避免误判
    leaf_map = {k: v[0] for k, v in leaf_codes.items() if len(v) == 1}
    group_map = {_norm_group(name): code for name, code in _TOP_GROUPS.items()}
    _HINT_INDEX = (leaf_map, group_map, code_name)
    return _HINT_INDEX


def _find_cls_hint_columns(data, mapping):
    """在未映射的列里识别“分类提示列”：末级分类名称列 / 大类名称列（设备类等）。"""
    leaf_map, group_map, _ = _hint_index()
    used = {v for v in mapping.values() if v is not None}
    maxc = max((len(r) for r in data), default=0)
    leaf_best = group_best = None
    for c in range(maxc):
        if c in used:
            continue
        vals = []
        for r in data:
            if c < len(r) and r[c] not in (None, ""):
                vals.append(_norm_hint(r[c]))
        if len(vals) < 2:
            continue
        lm = sum(1 for v in vals if v in leaf_map or (v.endswith("类") and v[:-1] in leaf_map))
        gm = sum(1 for v in vals if _norm_group(v) in group_map)
        lr, gr = lm / len(vals), gm / len(vals)
        if lr >= 0.5 and lm >= 2:
            if leaf_best is None or (lr, lm) > (leaf_best[1], leaf_best[2]):
                leaf_best = (c, lr, lm)
        if gr >= 0.5 and gm >= 2:
            if group_best is None or (gr, gm) > (group_best[1], group_best[2]):
                group_best = (c, gr, gm)
    return (leaf_best[0] if leaf_best else None,
            group_best[0] if group_best else None)


def _leaf_hint_code(v):
    if v in (None, ""):
        return None
    leaf_map, group_map, _ = _hint_index()
    s = _norm_hint(v)
    if s in leaf_map:
        return leaf_map[s]
    if s.endswith("类") and s[:-1] in leaf_map:
        return leaf_map[s[:-1]]
    return None


def _group_hint_code(v):
    if v in (None, ""):
        return None
    leaf_map, group_map, _ = _hint_index()
    return group_map.get(_norm_group(v))


def _detect_header_from_rows(raw):
    # 找“最像表头”的一行：按能匹配到的不同字段数打分，避免把“采购单位/送货单位”这类元信息行误当表头
    best = None
    for r_idx, r in enumerate(raw[:10]):
        fields = set()
        for v in r:
            nv = _norm(v)
            if not nv:
                continue
            for field, syns in SYNONYMS.items():
                if any(_norm(s) in nv for s in syns):
                    fields.add(field)
                    break
        if len(fields) >= 2:
            score = (len(fields), 1 if "name" in fields else 0)
            if best is None or score > best[0]:
                best = (score, r_idx, r)
    if best is not None:
        return best[1] + 1, [_norm(v) for v in best[2]]
    # 兼容旧逻辑：找不到结构化表头时，仍按常见表头关键字兜底
    for r_idx, r in enumerate(raw[:5]):
        hits = sum(1 for v in r if v not in (None, "") and any(h in _norm(v) for h in HEADER_HINTS))
        if hits >= 2:
            return r_idx + 1, [_norm(v) for v in r]
    return None, None


def _fix_cls_column(data, mapping):
    """分类列：在所有列里找值形如 'A05020199-xxx' 占比最高的列（≥40%）。"""
    best, best_ratio = None, 0.0
    ncol = max((len(r) for r in data), default=0)
    for c in range(ncol):
        vals = [str(r[c]).strip() for r in data if r[c] not in (None, "") and not str(r[c]).startswith("=")]
        if not vals:
            continue
        ratio = sum(1 for v in vals if GB_RE.match(v)) / len(vals)
        if ratio > best_ratio:
            best, best_ratio = c, ratio
    if best is not None and best_ratio >= 0.4:
        mapping["cls"] = best
    else:
        mapping.pop("cls", None)
    return mapping


def _infer_columns(rows):
    """无表头：按内容类型推断。返回 {字段: 列索引}。"""
    sample = rows[:10]
    if not sample:
        return {}
    ncol = max(len(r) for r in sample)
    kinds = []
    for c in range(ncol):
        k = {"int": 0, "num": 0, "short": 0, "long": 0, "text": 0, "empty": 0, "date": 0}
        for r in sample:
            v = r[c] if c < len(r) else None
            if v in (None, ""):
                k["empty"] += 1
            elif isinstance(v, (int, float)):
                k["num"] += 1
                if isinstance(v, int):
                    k["int"] += 1
            elif isinstance(v, (datetime.datetime, datetime.date)) or _to_date(v):
                k["date"] += 1
            elif _to_num(v) is not None:
                k["num"] += 1
            else:
                k["text"] += 1
                k["long" if len(str(v)) >= 10 else "short"] += 1
        kinds.append(k)
    col = {}
    text_cols = [c for c in range(ncol) if kinds[c]["text"] >= len(sample) * 0.5]
    if kinds and kinds[0]["int"] >= len(sample) * 0.6:
        col["seq"] = 0
    text_cols = [c for c in text_cols if c not in col.values()]
    if text_cols:
        col["name"] = text_cols[0]
    spec_cols = [c for c in text_cols if c != col.get("name") and kinds[c]["long"] >= len(sample) * 0.5]
    if spec_cols:
        col["spec"] = spec_cols[0]
    rest_text = [c for c in text_cols if c not in col.values()]
    unit_re = re.compile(r"^(台|个|套|张|只|把|件|块|项|组|米|批|箱|包|卷|副|辆|平方米|kg|KG|斤)")
    for c in rest_text:
        vals = [str(r[c]).strip() for r in sample if c < len(r) and r[c] not in (None, "")]
        if vals and sum(1 for v in vals if unit_re.match(v)) >= len(vals) * 0.6:
            col["unit"] = c
            break
    rest_text = [c for c in rest_text if c not in col.values()]
    if rest_text:
        uniq = {c: len({str(r[c]) for r in sample if c < len(r) and r[c] not in (None, "")}) for c in rest_text}
        col["brand"] = min(rest_text, key=lambda c: uniq[c])
    num_cols = [c for c in range(ncol) if kinds[c]["num"] >= len(sample) * 0.5 and c not in col.values()]
    if len(num_cols) >= 3:
        best = None
        for q in num_cols:
            for p_ in num_cols:
                for t in num_cols:
                    if len({q, p_, t}) < 3:
                        continue
                    ok = 0
                    for r in sample:
                        a, b, c_ = (_to_num(r[q]) if q < len(r) else None, _to_num(r[p_]) if p_ < len(r) else None, _to_num(r[t]) if t < len(r) else None)
                        if a is not None and b is not None and c_ is not None and abs(a * b - c_) < 0.51:
                            ok += 1
                    if best is None or ok > best[0]:
                        best = (ok, q, p_, t)
        if best and best[0] >= len(sample) * 0.5:
            _, q, p_, t = best
            col["qty"], col["price"], col["total"] = q, p_, t
        else:
            col["qty"], col["price"], col["total"] = num_cols[0], num_cols[1], num_cols[2]
    elif len(num_cols) == 2:
        col["qty"], col["total"] = num_cols[0], num_cols[1]
    elif len(num_cols) == 1:
        col["total"] = num_cols[0]
    return col


def _clean_text(v):
    if v in (None, ""):
        return ""
    s = str(v).replace("\r", "").replace("\n", "").strip()
    return "" if s.startswith("=DISPIMG") else s


def _norm_name(s):
    return re.sub(r"\s+", " ", str(s).replace("\n", "").strip())


def clean_spec(v):
    """规格：只取第一段“1.规格：…”（与施悦做法一致），去掉序号前缀。"""
    if v in (None, ""):
        return ""
    s = str(v).replace("\r", "\n")
    segs = [x.strip() for x in re.split(r"\n+", s) if x.strip()]
    if len(segs) == 1:
        segs = [x.strip() for x in re.split(r"(?<=[^\d])\d{1,2}[\.、](?=[^\d])", segs[0]) if x.strip()]
    def _strip(s):
        s = re.sub(r"^\s*\d{1,2}\s*[\.、]\s*", "", s).strip()
        return re.sub(r"^(规格|尺寸)（[^）]*）[^：:]{0,20}[：:]\s*", "", s)   # 去掉 “规格（单位：mm；可偏离：±10%）：” 前缀
    first = next((x for x in segs if "规格" in x[:4] or "尺寸" in x[:4]), segs[0] if segs else "")
    parts = [_strip(first)]
    # 其他段落：只保留含“型号”的段落（材质/说明等丢弃），与施悦做法一致
    for x in segs:
        if x is not first and "型号" in x and not re.search(r"型号[：:]\s*(定制|无|常规|/|\s*$)", x):
            parts.append(_strip(x))
    return re.sub(r"[\s，,、；;]+$", "", "，".join(p for p in parts if p).strip())


def parse_input(path, sheet=None):
    path = ensure_xlsx(path)          # 旧版 .xls 自动转 .xlsx
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    raw = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    header_row, headers = _detect_header_from_rows(raw)
    data_offset = 0
    if header_row:
        # 支持两级表头：如“第一次合同期限”下面还有“数量/金额”子表头
        hr0 = header_row - 1
        subrows = []
        r = hr0 + 1
        while r < len(raw) and len(subrows) < 2:
            row = raw[r]
            hints = sum(1 for v in row if v not in (None, "")
                        and any(h in _norm(v) for h in HEADER_HINTS))
            has_num = any(v not in (None, "") and (isinstance(v, (int, float)) or _to_num(v) is not None)
                          for v in row)
            if hints >= 2 and not has_num:
                subrows.append(r)
                r += 1
            else:
                break
        if subrows:
            maxc = max([len(raw[hr0])] + [len(raw[i]) for i in subrows])
            combined = []
            for c in range(maxc):
                parts = []
                base = raw[hr0][c] if c < len(raw[hr0]) else None
                if base not in (None, ""):
                    parts.append(_norm(base))
                for i in subrows:
                    v = raw[i][c] if c < len(raw[i]) else None
                    if v not in (None, ""):
                        parts.append(_norm(v))
                combined.append(_norm(" ".join(parts)) if parts else "")
            headers = combined
            data_offset = len(subrows)
        mapping = {k: _pick(headers, v) for k, v in SYNONYMS.items()}
        mapping = {k: v for k, v in mapping.items() if v is not None}
        data = raw[header_row + data_offset:]
        mapping = _fix_cls_column(data, mapping)
        leaf_col, group_col = _find_cls_hint_columns(data, mapping)
    else:
        data = raw
        nonempty = [r for r in raw if any(v not in (None, "") for v in r)]
        mapping = _infer_columns(nonempty)
        mapping = _fix_cls_column(nonempty, mapping)
        leaf_col, group_col = _find_cls_hint_columns(nonempty, mapping)
    out_rows, sections, warnings = [], [], []
    src_base = (header_row or 0) + data_offset
    project = {"user": None, "dept": None, "manager": None, "mgmt_dept": None, "location": None, "date": None}
    last_section = None
    for i, r in enumerate(data):
        if all(v in (None, "") for v in r):
            continue
        g = lambda k: (r[mapping[k]] if k in mapping and mapping[k] < len(r) else None)
        name = g("name")
        first = r[0] if r else None
        if isinstance(first, str) and SECTION_RE.match(first) and (name in (None, "")) and g("qty") in (None, ""):
            last_section = SECTION_RE.match(first).group(1).strip()
            sections.append({"row": src_base + i + 1, "title": last_section})
            continue
        if name in (None, ""):
            continue
        name = _norm_name(str(name))
        if SKIP_NAME_RE.match(name):
            continue
        qty, price, total = _to_num(g("qty")), _to_num(g("price")), _to_num(g("total"))
        if qty is None and total is None:
            warnings.append(f"第{src_base + i + 1}行「{name}」无数量也无金额，已跳过")
            continue
        if price is None and qty and total is not None:
            price = total / qty
        if total is None and price is not None and qty:
            total = price * qty
        cls_val = _clean_text(g("cls"))
        leaf_code = (_leaf_hint_code(r[leaf_col])
                     if leaf_col is not None and leaf_col < len(r) else None)
        if not cls_val and leaf_code:
            leaf_name = _hint_index()[2].get(leaf_code, "")
            cls_val = f"{leaf_code}-{leaf_name}" if leaf_name else leaf_code
        group_code = (_group_hint_code(r[group_col])
                      if group_col is not None and group_col < len(r) else None)
        row = {
            "src_row": src_base + i + 1,
            "section": last_section,
            "name": name,
            "spec": clean_spec(g("spec")),
            "brand": _clean_text(g("brand")),
            "unit": _clean_text(g("unit")),
            "qty": qty, "price": price, "total": total,
            "cls": cls_val,
            "cls_group": group_code or "",
            "user": _clean_text(g("user")), "dept": _clean_text(g("dept")),
            "manager": _clean_text(g("manager")), "mgmt_dept": _clean_text(g("mgmt_dept")),
            "location": _clean_text(g("location")), "date": _to_date(g("date")),
            "note": _clean_text(g("note")),
        }
        for k in ("user", "dept", "manager", "mgmt_dept", "location", "date"):
            if row[k] not in (None, "") and project[k] is None:
                project[k] = row[k]
        extra = {}
        if headers:
            used_cols = {c for c in mapping.values() if c is not None}
            if leaf_col is not None:
                used_cols.add(leaf_col)
            if group_col is not None:
                used_cols.add(group_col)
            for c, v in enumerate(r):
                if c in used_cols or v in (None, ""):
                    continue
                h = _clean_text(headers[c] if c < len(headers) else "")
                if h:
                    extra[str(h)] = _clean_text(v)
        row["_extra"] = extra
        out_rows.append(row)
    if mapping.get("name") is None:
        warnings.append("未能识别名称列，请检查输入表格式")
    return {"rows": out_rows, "project": project, "sections": sections, "mapping": mapping,
            "header_row": header_row, "warnings": warnings}
