# -*- coding: utf-8 -*-
"""从“带坐标的文字片段/OCR 词”中还原表格并转成资产行。

图片、扫描件 PDF、文字型 PDF（pypdf visitor 坐标）共用同一套表格还原逻辑：
  1. 用表头关键字估计页面倾斜（扫描件可能有 1° 左右倾斜）；
  2. 按倾斜校正后的 y 坐标分行；
  3. 用整张表的 x 投影找列间空白，得到列区间；
  4. 每个词/片段归到最近表头列，输出与 parse_input 相同结构的资产行。
"""
import re

from .parse_input import SKIP_NAME_RE, _clean_text, _norm_name, _to_date, _to_num

HEADER_KEYWORDS = [
    ("name", ["资产名称", "设备名称", "货物名称", "产品名称", "商品名称", "项目名称", "项目内容",
              "品名", "名称", "书名", "货品名称"]),
    ("spec", ["规格型号", "品牌型号", "规格/型号", "规格", "型号", "技术参数", "配置"]),
    ("brand", ["品牌", "生产厂家", "厂家", "制造商"]),
    ("unit", ["数量计量单位", "计量单位", "单位"]),
    ("qty", ["数量/面积", "入固数量", "采购数量", "数量"]),
    ("price", ["入固单价", "单价", "定价"]),
    ("total", ["价税合计", "含税金额", "实洋", "合计金额", "总金额", "总价", "小计", "金额",
               "码洋", "资产原值", "原值", "合计"]),
    ("cls", ["国标分类", "资产分类", "分类编码", "国标编码", "分类", "类别"]),
    ("date", ["验收日期", "取得日期", "到货日期", "入库日期", "日期"]),
    ("location", ["存放地点", "存放位置", "位置"]),
    ("note", ["备注"]),
]
TOTAL_PREF = ["实洋", "价税合计", "含税金额", "合计金额", "总金额", "总价", "小计", "金额",
              "资产原值", "原值", "码洋", "合计"]
PRICE_PREF = ["单价", "入固单价", "定价"]
UNIT_PREF = ["数量计量单位", "计量单位", "单位"]
NAME_PREF = ["资产名称", "设备名称", "货物名称", "产品名称", "商品名称", "品名", "名称", "书名"]


def _norm_header(s):
    s = str(s or "").replace("\n", "").replace("\r", "")
    s = s.replace("（", "(").replace("）", ")").replace("：", "")
    s = re.sub(r"\([^)]*\)", "", s)          # 去掉单位括号，如 单价（元）
    s = re.sub(r"[\s*:：]+", "", s)
    return s.strip()


def match_header_cell(text):
    """表头文字 -> (字段, 关键字)。匹配不到返回 None。"""
    s = _norm_header(text)
    if not s or s in ("序号", "条码", "编号", "单位资产编号", "条形码", "名称单位"):
        return None
    for field, kws in HEADER_KEYWORDS:
        for kw in kws:
            if s == kw:
                return field, kw
    for field, kws in HEADER_KEYWORDS:
        for kw in kws:
            if kw in s:
                if field == "unit" and ("名称" in s or "资产编号" in s):
                    continue
                if field == "name" and s in ("单位名称", "供应商名称", "销售方名称", "购买方名称"):
                    continue
                return field, kw
    return None


def _pick_header_columns(cells):
    """cells: [{'t':...}]。返回 {字段: 格子索引}，同字段多个候选按优先级选。"""
    candidates = {}
    for idx, c in enumerate(cells):
        m = match_header_cell(c["t"])
        if not m:
            continue
        field, kw = m
        candidates.setdefault(field, []).append((idx, kw))
    chosen = {}
    prefs = {"total": TOTAL_PREF, "price": PRICE_PREF, "unit": UNIT_PREF, "name": NAME_PREF}
    for field, cands in candidates.items():
        pref = prefs.get(field)
        if len(cands) == 1 or not pref:
            chosen[field] = cands[0][0]
        else:
            def score(item):
                _, kw = item
                return pref.index(kw) if kw in pref else len(pref)
            chosen[field] = min(cands, key=score)[0]
    return chosen


# ---------------------------------------------------------------- 坐标工具
def _center(token):
    return token["x"] + token.get("w", 0) / 2


def _height_median(tokens):
    hs = sorted(t["h"] for t in tokens if t.get("h"))
    return hs[len(hs) // 2] if hs else 20


def _merge_tokens(tokens, gap):
    cells = []
    for w in sorted(tokens, key=lambda t: t["x"]):
        if cells and w["x"] - (cells[-1]["x"] + cells[-1]["w"]) <= gap:
            c = cells[-1]
            c["t"] += w["t"]
            c["w"] = max(c["w"], w["x"] + w["w"] - c["x"])
            c["h"] = max(c["h"], w.get("h", 0))
        else:
            cells.append({"t": w["t"], "x": w["x"], "y": w["y"], "w": w["w"], "h": w["h"]})
    return cells


def _x_clusters(tokens, gap_min):
    """按 x 投影找列：空白宽度 >= gap_min 处切分。返回 [(x1,x2)]。"""
    tokens = [t for t in tokens if t.get("t")]
    if not tokens:
        return []
    wmax = int(max(t["x"] + t["w"] for t in tokens)) + 2
    diff = [0] * (wmax + 2)
    for t in tokens:
        a = max(0, int(t["x"]))
        b = min(wmax, int(t["x"] + t["w"]) + 1)
        if b > a:
            diff[a] += 1
            diff[b] -= 1
    clusters, active, cur_start, blank_start = [], False, 0, 0
    run = 0
    for x in range(wmax):
        run += diff[x]
        if run > 0:
            if not active:
                if clusters and blank_start and (x - blank_start) < gap_min:
                    cur_start = clusters[-1][0]
                    clusters.pop()
                else:
                    cur_start = x
                active = True
            blank_start = 0
        else:
            if active:
                active = False
                clusters.append((cur_start, x - 1))
                blank_start = x
    if active:
        clusters.append((cur_start, wmax - 1))
    return [c for c in clusters if c[1] - c[0] >= 2]


def _estimate_slope(cells):
    """用表头关键字格子估算倾斜斜率（dy/dx）。
    用 RANSAC 找“同一条表头线”上最多的格子，避免正文中的“合计/单位”等词把回归带偏。
    """
    pts = []
    for c in cells:
        s = str(c.get("t", ""))
        if len(s) > 12:
            continue
        m = match_header_cell(s)
        if m and m[0] != "name":     # 资产名称/序号这类最稳定，但部分表头会被拆开；只避开误匹配多的字段
            pts.append((_center(c), c["y"] + c.get("h", 0) / 2, c.get("h", 20)))
    if len(pts) < 3:
        return 0.0
    hs = sorted(p[2] for p in pts if p[2])
    med_h = hs[len(hs) // 2] if hs else 20
    tol = max(3.0, med_h * 0.7)
    best = None
    for i in range(len(pts)):
        for j in range(i + 1, len(pts)):
            x1, y1, _ = pts[i]
            x2, y2, _ = pts[j]
            if abs(x2 - x1) < 80:       # 太近的两点估算斜率不稳
                continue
            slope = (y2 - y1) / (x2 - x1)
            if abs(slope) > 0.08:        # 超过约 4.5°，基本不是表格倾斜
                continue
            a = y1 - slope * x1
            inliers = [p for p in pts if abs(p[1] - (a + slope * p[0])) <= tol]
            if len(inliers) < 3:
                continue
            xs = [p[0] for p in inliers]
            spread = max(xs) - min(xs)
            score = (len(inliers), spread)
            if best is None or score > best[0]:
                best = (score, slope, inliers)
    if best is None:
        return 0.0
    inliers = best[2]
    xs = [p[0] for p in inliers]
    ys = [p[1] for p in inliers]
    mx, my = sum(xs) / len(xs), sum(ys) / len(ys)
    den = sum((x - mx) ** 2 for x in xs)
    if den <= 1e-6:
        return 0.0
    slope = sum((x - mx) * (y - my) for x, y in zip(xs, ys)) / den
    return slope if abs(slope) <= 0.08 else 0.0


def _group_rows(tokens, slope):
    tokens = [t for t in tokens if t.get("t", "").strip()]
    if not tokens:
        return []
    med_h = _height_median(tokens)
    tol = max(8.0, med_h * 0.8)
    rows = []
    for t in sorted(tokens, key=lambda t: t["y"] + t["h"] / 2 - slope * _center(t)):
        cy = t["y"] + t["h"] / 2 - slope * _center(t)
        placed = False
        for r in rows:
            if abs(cy - r["cy"]) <= tol:
                r["tokens"].append(t)
                # 用每个词的校正中心重新平均
                r["cy"] = sum(x["y"] + x["h"] / 2 - slope * _center(x) for x in r["tokens"]) / len(r["tokens"])
                placed = True
                break
        if not placed:
            rows.append({"cy": cy, "tokens": [t]})
    rows.sort(key=lambda r: r["cy"])
    return rows


def _header_cells(row, merge):
    tokens = row["tokens"]
    if merge:
        gap = max(24.0, _height_median(tokens) * 1.3)
        return _merge_tokens(tokens, gap)
    return [dict(t) for t in sorted(tokens, key=lambda t: t["x"])]


def _header_fields(row, merge):
    cells = _header_cells(row, merge)
    cols = _pick_header_columns(cells)
    ok = ("name" in cols and len(cols) >= 3
          and any(k in cols for k in ("qty", "price", "total")))
    return ok, cells, cols


def _num_from_tokens(tokens, amount=False):
    # 只有“带数字的词”或独立小数点参与拼接；OCR 误识别的独立逗号/句号丢弃
    toks = [t for t in sorted(tokens, key=lambda t: t["x"])
            if any(ch.isdigit() for ch in str(t["t"])) or str(t["t"]).strip() in (".", "．")]
    if not toks:
        return None
    text = "".join(str(t["t"]).strip() for t in toks)
    text = (text.replace(" ", "").replace("，", ",").replace("．", ".").replace("。", ".")
            .replace("¥", "").replace("￥", ""))
    if not text:
        return None
    if amount and "." not in text and "," not in text and len(toks) >= 2:
        last = str(toks[-1]["t"]).strip()
        prev = "".join(str(t["t"]).strip() for t in toks[:-1])
        if re.fullmatch(r"\d{2}", last) and re.fullmatch(r"\d+", prev):
            # OCR 常把 “20.00” 的小数点漏掉，只剩 “20” “00” 两个词
            text = prev + "." + last
    return _to_num(text)


def _text_from_tokens(tokens):
    return "".join(str(t["t"]).strip() for t in sorted(tokens, key=lambda t: t["x"]))


_UNIT_WORD_RE = re.compile(
    r"^(台|套|套件|个|张|只|把|件|块|项|组|米|批|箱|包|卷|副|辆|本|册|片|根|条|支|枚|对|份|"
    r"桶|瓶|盒|袋|捆|平方米|平米|㎡|m2|m3|立方米|立方|kg|KG|公斤|斤|克|g|升|L|l)$")


def _unit_from_tokens(tokens):
    """单位列有时会混入中间合同金额等 OCR 噪声，只取真正的单位词。"""
    for t in sorted(tokens, key=lambda t: t["x"]):
        s = str(t["t"]).strip()
        if _UNIT_WORD_RE.match(s):
            return s
    for t in sorted(tokens, key=lambda t: t["x"]):
        s = str(t["t"]).strip()
        if s and not any(ch.isdigit() for ch in s) and len(s) <= 6:
            return s
    return _text_from_tokens(tokens)


def _field_text(tokens):
    """同一个格子里的文字可能被 OCR 拆成多行（换行单元格）：按行、行内按 x 拼接。"""
    toks = [t for t in (tokens or []) if str(t.get("t", "")).strip()]
    if not toks:
        return ""
    med = _height_median(toks)
    tol = max(6.0, med * 0.7)
    rows = []
    for t in sorted(toks, key=lambda t: (t["y"] + t.get("h", 0) / 2, t["x"])):
        cy = t["y"] + t.get("h", 0) / 2
        if rows and abs(cy - rows[-1]["cy"]) <= tol:
            rows[-1]["tokens"].append(t)
            rows[-1]["cy"] = sum(x["y"] + x.get("h", 0) / 2 for x in rows[-1]["tokens"]) / len(rows[-1]["tokens"])
        else:
            rows.append({"cy": cy, "tokens": [t]})
    return "".join(_text_from_tokens(r["tokens"]) for r in rows)


def _empty_row():
    return {"section": None, "name": "", "spec": "", "brand": "", "unit": "",
            "qty": None, "price": None, "total": None, "cls": "", "user": "", "dept": "",
            "manager": "", "mgmt_dept": "", "location": "", "date": None, "note": ""}


def _date_from_text(text):
    m = re.search(r"(?:入库|验收|取得|到货|使用)日期[：:\s]*(\d{4}\s*[-./年]\s*\d{1,2}\s*[-./月]\s*\d{1,2}\s*日?)",
                  text or "")
    if m:
        return _to_date(re.sub(r"\s+", "", m.group(1)))
    return None


def parse_tables(tokens, slope=0.0, merge_header=True):
    """核心：tokens 带坐标。返回 {rows, header, warnings, date}。"""
    rows_raw = _group_rows(tokens, slope)
    headers = []
    for idx, row in enumerate(rows_raw):
        ok, cells, cols = _header_fields(row, merge_header)
        if ok:
            headers.append((idx, cells, cols))
    out, warnings, header_info, project_date = [], [], None, None
    # 表头上方的文字里找日期
    for idx, row in enumerate(rows_raw):
        if headers and idx >= headers[0][0]:
            break
        d = _date_from_text(_text_from_tokens(row["tokens"]))
        if d and project_date is None:
            project_date = d
    for hi, (idx, header_cells, cols) in enumerate(headers):
        end = headers[hi + 1][0] if hi + 1 < len(headers) else len(rows_raw)
        data_rows = rows_raw[idx + 1:end]
        header_info = {
            "fields": sorted(cols.keys()),
            "header_text": " | ".join(c["t"] for c in header_cells),
        }
        if not data_rows:
            continue
        col_field = {}
        for field, ci in cols.items():
            col_field[ci] = field
        hcenters = [(_center(c), col_field.get(ci)) for ci, c in enumerate(header_cells)]
        cluster_fields = None
        data_tokens = [t for r in data_rows for t in r["tokens"]]
        med_h = _height_median(data_tokens)
        if merge_header:
            # OCR 词很碎：先用数据区全部词的 x 投影找列，再把列归到最近表头
            clusters = _x_clusters(data_tokens, max(8.0, med_h * 0.6))
            if not clusters:
                continue
            cluster_fields = []
            for x1, x2 in clusters:
                cx = (x1 + x2) / 2
                j = min(range(len(hcenters)), key=lambda k: abs(hcenters[k][0] - cx))
                cluster_fields.append((x1, x2, hcenters[j][1]))
            # 竖排表头（数量/单位被 OCR 拆散）导致单位列没映射时，按该列数据值兜底识别
            if all(f != "unit" for _, _, f in cluster_fields):
                best = None
                for ci, (x1, x2, f) in enumerate(cluster_fields):
                    if f:
                        continue
                    vals = [str(t["t"]).strip() for t in data_tokens
                            if x1 <= _center(t) <= x2 and str(t["t"]).strip()]
                    if not vals:
                        continue
                    ratio = sum(1 for v in vals if _UNIT_WORD_RE.match(v)) / len(vals)
                    if ratio >= 0.5 and (best is None or ratio > best[0]):
                        best = (ratio, ci)
                if best:
                    x1, x2, _ = cluster_fields[best[1]]
                    cluster_fields[best[1]] = (x1, x2, "unit")
        elif "unit" not in cols:
            # PDF 格子模式：表头“单位”竖排/被拆时，按该列数据是否都是台/套/项等识别单位列
            best = None
            for hi, (hc, f) in enumerate(hcenters):
                if f:
                    continue
                vals = []
                for r in data_rows:
                    for t in r["tokens"]:
                        cx = _center(t)
                        jj = min(range(len(hcenters)), key=lambda k: abs(hcenters[k][0] - cx))
                        if jj == hi:
                            s = str(t.get("t", "")).strip()
                            if s:
                                vals.append(s)
                if not vals:
                    continue
                ratio = sum(1 for v in vals if _UNIT_WORD_RE.match(v)) / len(vals)
                if ratio >= 0.5 and (best is None or ratio > best[0]):
                    best = (ratio, hi)
            if best:
                hcenters[best[1]] = (hcenters[best[1]][0], "unit")

        def _row_per_field(r):
            per_field = {}
            for t in r["tokens"]:
                cx = _center(t)
                if cluster_fields is not None:
                    j = min(range(len(cluster_fields)),
                            key=lambda k: 0 if cluster_fields[k][0] <= cx <= cluster_fields[k][1]
                            else min(abs(cx - cluster_fields[k][0]), abs(cx - cluster_fields[k][1])))
                    field = cluster_fields[j][2]
                else:
                    # PDF 文字片段本身就是一个单元格，直接归到最近表头列
                    j = min(range(len(hcenters)), key=lambda k: abs(hcenters[k][0] - cx))
                    field = hcenters[j][1]
                if field:
                    per_field.setdefault(field, []).append(t)
            return per_field

        # 先按行组记录；换行单元格会把一个物品拆成“无金额的续行”，稍后归并到最近的有金额行
        records = []
        for r in data_rows:
            per_field = _row_per_field(r)
            joined = _text_from_tokens(r["tokens"])
            qty = _num_from_tokens(per_field.get("qty", []))
            price = _num_from_tokens(per_field.get("price", []), amount=True)
            total = _num_from_tokens(per_field.get("total", []), amount=True)
            records.append({"fields": per_field, "joined": joined, "cy": r["cy"],
                            "qty": qty, "price": price, "total": total,
                            "has_amount": any(x is not None for x in (qty, price, total))})
        numeric_ids = [i for i, rec in enumerate(records) if rec["has_amount"]]
        merge_max = max(10.0, med_h * 1.25)
        merges = {i: [] for i in numeric_ids}
        attached = set()
        for i, rec in enumerate(records):
            if rec["has_amount"]:
                continue
            if re.search(r"(合计|总计|小计|大写|人民币)", rec["joined"]):
                continue
            if not any(rec["fields"].get(f) for f in
                       ("name", "spec", "brand", "unit", "cls", "location", "date", "note")):
                continue
            best = None
            for j in numeric_ids:
                d = abs(records[j]["cy"] - rec["cy"])
                if best is None or d < best[0]:
                    best = (d, j)
            if best and best[0] <= merge_max:
                merges[best[1]].append(i)
                attached.add(i)
        text_fields = ("name", "spec", "brand", "unit", "cls", "location", "date", "note")
        for j in numeric_ids:
            rec = records[j]
            merged = {}
            for idx in merges[j] + [j]:
                for f, ts in records[idx]["fields"].items():
                    if f in text_fields:
                        merged.setdefault(f, []).extend(ts)
            name = _norm_name(_field_text(merged.get("name", [])))
            if not name or SKIP_NAME_RE.match(name):
                continue
            qty, price, total = rec["qty"], rec["price"], rec["total"]
            if qty is None and price and total:
                q = total / price
                if abs(q - round(q)) < 0.001:
                    qty = int(round(q))
            if price is None and qty and total is not None:
                price = total / qty
            if total is None and price is not None and qty:
                total = price * qty
            rr = _empty_row()
            rr.update({
                "name": name,
                "spec": _clean_text(_field_text(merged.get("spec", []))),
                "brand": _clean_text(_field_text(merged.get("brand", []))),
                "unit": _clean_text(_unit_from_tokens(merged.get("unit", []))),
                "qty": qty, "price": price, "total": total,
                "cls": _clean_text(_field_text(merged.get("cls", []))),
                "location": _clean_text(_field_text(merged.get("location", []))),
                "date": _to_date(_field_text(merged.get("date", []))),
                "note": _clean_text(_field_text(merged.get("note", []))),
            })
            out.append(rr)
        for i, rec in enumerate(records):
            if rec["has_amount"] or i in attached:
                continue
            if re.search(r"(合计|总计|小计|大写|人民币)", rec["joined"]):
                continue
            name = _norm_name(_field_text(rec["fields"].get("name", [])))
            if name and not SKIP_NAME_RE.match(name):
                warnings.append(f"第{len(out) + 1}个识别行「{name}」缺少数量和金额，已跳过")
    return {"rows": out, "header": header_info, "warnings": warnings, "date": project_date}


# ---------------------------------------------------------------- 对外入口
def ocr_line_cells(words):
    """按 OCR 返回的行号合并成格子（用于倾斜估计）。"""
    by_line = {}
    for w in words:
        by_line.setdefault(w.get("line", id(w)), []).append(w)
    cells = []
    for ws in by_line.values():
        x1 = min(w["x"] for w in ws)
        x2 = max(w["x"] + w["w"] for w in ws)
        y1 = min(w["y"] for w in ws)
        y2 = max(w["y"] + w["h"] for w in ws)
        cells.append({"t": "".join(w["t"] for w in sorted(ws, key=lambda w: w["x"])),
                      "x": x1, "y": y1, "w": x2 - x1, "h": y2 - y1})
    return cells


def rows_from_ocr_words(words, slope=None):
    if slope is None:
        slope = _estimate_slope(ocr_line_cells(words))
    return parse_tables(words, slope, merge_header=True)


def rows_from_fragments(frags):
    # PDF 文字坐标本身不会像扫描件那样倾斜，不做斜率回归，避免被零散“表头词”带偏
    return parse_tables(frags, 0.0, merge_header=False)


def rows_from_cells(cells, estimate_skew=True, merge_header=False, slope=None):
    """任意带坐标的格子（RapidOCR 结果 / PDF 文字片段）→ 表格资产行。"""
    if slope is None:
        slope = _estimate_slope(cells) if estimate_skew else 0.0
    return parse_tables(cells, slope, merge_header=merge_header)


def pdf_text_fragments(page):
    """pypdf 页面文字 -> [{t,x,y,w,h}]，无文字返回 []。"""
    frags = []

    def visitor(text, cm, tm, font_dict, font_size):
        t = (text or "").replace("\n", "").replace("\r", "").strip()
        if not t:
            return
        size = abs(float(font_size or tm[0] or 9)) or 9
        w = 0.0
        for ch in t:
            w += size if ord(ch) > 0x2E7F else size * 0.55
        # pypdf 的 y 轴向上，这里翻成“越往下 y 越大”，与 OCR 坐标一致
        frags.append({"t": t, "x": float(tm[4]), "y": -float(tm[5]),
                      "w": max(w, size * 0.6), "h": size})

    try:
        page.extract_text(visitor_text=visitor)
    except TypeError:
        page.extract_text()
        return []
    return frags
