# -*- coding: utf-8 -*-
"""压缩包/多格式输入解析：zip/rar（内含 xlsx/xls/pdf/图片）→ 资产行。

  - zip：zipfile 安全解压（防目录穿越、限制文件数与总大小），GBK 文件名自动纠正
  - rar：调用 Windows 自带 tar.exe（libarchive 支持 rar 读取）
  - xlsx/xls：parse_input（旧版 xls 复用 convert.ensure_xlsx）
  - pdf：pypdf 取文字层 / 页面图片，统一交当前配置的视觉模型（DeepSeek）识别
  - 图片：直接交当前配置的视觉模型识别；不再调用本地 OCR
解析结果按源文件缓存，Web 的“解析预览”和“生成”不会重复调用模型。
"""
import collections
import hashlib
import os
import pickle
import re
import shutil
import subprocess
import tempfile
import threading
import time

from . import config
from .parse_input import parse_input
from .table_parse import pdf_text_fragments

EXCEL_EXT = (".xlsx", ".xlsm", ".xls")
IMAGE_EXT = (".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff")
ARCHIVE_EXT = (".zip", ".rar", ".7z")
MAX_FILES = 300
MAX_TOTAL_BYTES = 500 * 1024 * 1024
MAX_PDF_PAGES = 15
MAX_PDF_IMAGES = 30

_CACHE = {}
_CACHE_LOCK = threading.Lock()
_PARSE_CACHE_VERSION = 1
_DISK_CACHE_DIR = os.path.join(config.OUT_DIR, "parse_cache")


def _disk_cache_path(key):
    ap = os.path.abspath(key[0])
    root = os.path.abspath(config.OUT_DIR) + os.sep
    if not ap.startswith(root):
        return None
    sig = f"{_PARSE_CACHE_VERSION}|{key[0]}|{key[1]}|{key[2]}|{key[3]}"
    return os.path.join(_DISK_CACHE_DIR, hashlib.sha1(sig.encode("utf-8")).hexdigest() + ".pkl")


def _load_disk_cache(p):
    if not p or not os.path.exists(p):
        return None
    try:
        with open(p, "rb") as f:
            obj = pickle.load(f)
        return obj if isinstance(obj, dict) and isinstance(obj.get("rows"), list) else None
    except Exception:
        return None


def _save_disk_cache(p, parsed):
    if not p:
        return
    try:
        os.makedirs(_DISK_CACHE_DIR, exist_ok=True)
        tmp = p + ".tmp"
        with open(tmp, "wb") as f:
            pickle.dump(parsed, f)
        os.replace(tmp, p)
        # 简单限制缓存数量，防止长期运行堆积
        files = [x for x in os.listdir(_DISK_CACHE_DIR) if x.endswith(".pkl")]
        if len(files) > 300:
            files.sort(key=lambda x: os.path.getmtime(os.path.join(_DISK_CACHE_DIR, x)))
            for old in files[:len(files) - 300]:
                try:
                    os.remove(os.path.join(_DISK_CACHE_DIR, old))
                except OSError:
                    pass
    except Exception:
        pass


def _ext(path):
    return os.path.splitext(str(path))[1].lower()


def _is_archive(path):
    return _ext(path) in ARCHIVE_EXT


# ---------------------------------------------------------------- 解压
def _decode_zip_name(info):
    if info.flag_bits & 0x800:
        return info.filename
    try:
        return info.filename.encode("cp437").decode("gbk")
    except Exception:
        return info.filename


def _safe_rel(name):
    name = name.replace("\\", "/")
    parts = [p for p in name.split("/") if p not in ("", ".", "..")]
    return os.path.join(*parts) if parts else ""


def _extract_zip(path, dest):
    import zipfile
    entries = []
    with zipfile.ZipFile(path) as z:
        infos = [i for i in z.infolist()
                 if not i.is_dir() and not i.filename.startswith("__MACOSX/")
                 and os.path.basename(i.filename) not in (".DS_Store", "Thumbs.db")]
        if len(infos) > MAX_FILES:
            raise RuntimeError(f"压缩包内文件过多（{len(infos)} 个，上限 {MAX_FILES}），请拆分后重试")
        total = sum(i.file_size for i in infos)
        if total > MAX_TOTAL_BYTES:
            raise RuntimeError(f"压缩包解压后过大（{total / 1048576:.0f} MB，上限 {MAX_TOTAL_BYTES // 1048576} MB）")
        for info in infos:
            rel = _safe_rel(_decode_zip_name(info))
            if not rel:
                continue
            target = os.path.abspath(os.path.join(dest, rel))
            if not target.startswith(os.path.abspath(dest) + os.sep):
                continue
            os.makedirs(os.path.dirname(target), exist_ok=True)
            with z.open(info) as src, open(target, "wb") as dst:
                shutil.copyfileobj(src, dst)
            entries.append({"path": target, "rel": rel, "name": os.path.basename(rel), "ext": _ext(rel)})
    return entries


def _extract_rar(path, dest):
    tar = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "tar.exe")
    exe = tar if os.path.exists(tar) else shutil.which("tar")
    if not exe:
        raise RuntimeError("当前系统缺少 tar.exe，无法解压 .rar；请改用 .zip 或解压后上传")
    flags = 0x08000000 if os.name == "nt" else 0
    listing = subprocess.run([exe, "-tf", path], capture_output=True, timeout=120, creationflags=flags)
    if listing.returncode != 0:
        raise RuntimeError(".rar 读取失败：" + listing.stderr.decode("utf-8", "replace")[:200])
    names = [n for n in listing.stdout.decode("utf-8", "replace").splitlines() if n.strip()]
    if len(names) > MAX_FILES:
        raise RuntimeError(f"压缩包内文件过多（{len(names)} 个，上限 {MAX_FILES}），请拆分后重试")
    proc = subprocess.run([exe, "-xf", path, "-C", dest], capture_output=True, timeout=300, creationflags=flags)
    if proc.returncode != 0:
        raise RuntimeError(".rar 解压失败（可能加密或格式过新）：" + proc.stderr.decode("utf-8", "replace")[:200])
    entries = []
    for dirpath, dirnames, filenames in os.walk(dest):
        for f in filenames:
            p = os.path.join(dirpath, f)
            rel = os.path.relpath(p, dest)
            entries.append({"path": p, "rel": rel, "name": f, "ext": _ext(f)})
    return entries


def extract_files(path):
    """返回 (文件列表, 需要清理的临时目录或 None)；不是压缩包时返回 [该文件本身]。"""
    if not _is_archive(path):
        return ([{"path": path, "rel": os.path.basename(path), "name": os.path.basename(path),
                  "ext": _ext(path)}], None)
    if _ext(path) == ".7z":
        raise RuntimeError("暂不支持 .7z，请改打包为 .zip 或解压后上传")
    dest = tempfile.mkdtemp(prefix="rk_extract_", dir=config.OUT_DIR)
    try:
        entries = _extract_zip(path, dest) if _ext(path) == ".zip" else _extract_rar(path, dest)
    except Exception:
        shutil.rmtree(dest, ignore_errors=True)
        raise
    return entries, dest


# ---------------------------------------------------------------- 结构化成败与文件名
_LOW_PRIORITY_RE = re.compile(r"(合同|发票|报账|验收单|验收报告|决算|年报|预算|指标|说明|报告|申请|审批|报价单?合同)")
_HIGH_PRIORITY_RE = re.compile(r"(清单|采购|送货|入固|分类|明细|采购单|送货单|入库单|资产清单|购书|购置)")
_COMPLETED_NAME_RE = re.compile(r"(资产信息卡|信息卡)")
_UNSUPPORTED_EXT = (".doc", ".docx", ".pdf.txt")


def _priority(ext, name):
    if ext in EXCEL_EXT:
        base = 0
    elif ext == ".pdf":
        base = 1
    elif ext in IMAGE_EXT:
        base = 2
    else:
        base = 9
    if _HIGH_PRIORITY_RE.search(name):
        base -= 0.5
    if _LOW_PRIORITY_RE.search(name):
        base += 2
    return base


def _looks_like_completed_card(path, name):
    if _COMPLETED_NAME_RE.search(name):
        return True
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True)
        sheets = wb.sheetnames
        wb.close()
        return any("信息卡" in s for s in sheets)
    except Exception:
        return False


def _parse_excel(path, rel, name):
    if _looks_like_completed_card(path, name):
        return {"name": rel, "kind": "excel", "status": "skipped", "reason": "疑似已完成的资产信息卡，跳过",
                "rows": [], "warnings": [], "mapping": {}, "header_row": None}
    from openpyxl import load_workbook
    try:
        wb = load_workbook(path, read_only=True)
        sheets = [s for s in wb.sheetnames if "枚举" not in s]
        wb.close()
    except Exception:
        sheets = [None]
    best = None
    for sheet in (sheets or [None]):
        try:
            parsed = parse_input(path, sheet=sheet)
        except Exception as e:
            continue
        n = len(parsed["rows"])
        if n and (best is None or n > len(best["rows"])):
            best = parsed
            best["sheet"] = sheet
    if best is None:
        return {"name": rel, "kind": "excel", "status": "no_items", "reason": "未识别到物品明细",
                "rows": [], "warnings": ["表格未能识别出物品行（可能不是清单或列名不规范）"],
                "mapping": {}, "header_row": None}
    return {"name": rel, "kind": "excel", "status": "ok", "rows": best["rows"],
            "warnings": best["warnings"], "mapping": best["mapping"],
            "header_row": best["header_row"], "sections": best["sections"],
            "project": best["project"], "sheet": best.get("sheet"),
            "header_text": None}


def _split_lines_from_frags(frags):
    """把 PDF 页面文字片段整理成几行文字，用于缺表头时给用户看预览。"""
    lines = collections.defaultdict(list)
    for f in frags:
        key = round(f["y"] / 6)
        lines[key].append((f["x"], f["t"]))
    return [" ".join(t for _, t in sorted(v)) for _, v in sorted(lines.items())][:30]


def _parse_pdf(path, rel, name):
    """PDF：有文字层的页把文字交给模型；扫描页把页面图片交给视觉模型；不再使用本地 OCR。"""
    from pypdf import PdfReader
    warnings, parts = [], []
    tmp = tempfile.mkdtemp(prefix="rk_pdfimg_", dir=config.OUT_DIR)
    try:
        try:
            reader = PdfReader(path)
        except Exception as e:
            shutil.rmtree(tmp, ignore_errors=True)
            return {"name": rel, "kind": "pdf", "status": "error", "reason": f"PDF 打不开：{type(e).__name__}",
                    "rows": [], "warnings": [str(e)[:200]], "mapping": {}, "header_row": None}
        pages = list(reader.pages)[:MAX_PDF_PAGES]
        if len(reader.pages) > MAX_PDF_PAGES:
            warnings.append(f"PDF 共 {len(reader.pages)} 页，只解析了前 {MAX_PDF_PAGES} 页")
        img_count = 0
        for pi, page in enumerate(pages):
            frags = pdf_text_fragments(page)
            chars = sum(len(f["t"]) for f in frags)
            if chars > 0:
                parts.append({"kind": "text", "label": f"第{pi+1}页文字",
                              "text": "\n".join(_split_lines_from_frags(frags))})
            if chars >= 120:
                continue
            try:
                images = list(page.images)
            except Exception as e:
                warnings.append(f"第{pi + 1}页提取图片失败：{type(e).__name__}")
                continue
            rot = int(getattr(page, "rotation", 0) or 0) % 360
            for ii, im in enumerate(images[:MAX_PDF_IMAGES - img_count]):
                try:
                    img = im.image
                    if img is None:
                        continue
                    if img.mode not in ("RGB", "L"):
                        img = img.convert("RGB")
                    if rot:
                        img = img.rotate(-rot, expand=True)
                    ip = os.path.join(tmp, f"p{pi}_{ii}.jpg")
                    img.save(ip, "JPEG", quality=85)
                    parts.append({"kind": "image", "label": f"第{pi + 1}页图片", "path": ip})
                    img_count += 1
                except Exception as e:
                    warnings.append(f"第{pi + 1}页图片处理失败：{type(e).__name__}")
            if img_count >= MAX_PDF_IMAGES:
                warnings.append(f"PDF 页面图片数达到上限 {MAX_PDF_IMAGES}，后续页面未交给模型")
                break
    finally:
        pass
    if not parts:
        shutil.rmtree(tmp, ignore_errors=True)
        return {"name": rel, "kind": "pdf", "status": "no_items",
                "reason": "PDF 没有可用文字或页面图片", "rows": [], "warnings": warnings[:10],
                "mapping": {}, "header_row": None, "preview": [], "project_date": None}
    try:
        from . import llm
        rows = llm.extract_items_multimodal(parts, hint=name)
    except Exception as e:
        shutil.rmtree(tmp, ignore_errors=True)
        return {"name": rel, "kind": "pdf", "status": "error",
                "reason": f"模型识别失败：{e}", "rows": [], "warnings": (warnings + [str(e)[:300]])[:10],
                "mapping": {}, "header_row": None, "preview": [], "project_date": None}
    if not rows:
        shutil.rmtree(tmp, ignore_errors=True)
        return {"name": rel, "kind": "pdf", "status": "no_items",
                "reason": "模型未识别到物品清单（可能不是合同货物清单，或模型未返回物品）",
                "rows": [], "warnings": warnings[:10], "mapping": {}, "header_row": None,
                "preview": [], "project_date": None}
    warnings.append("物品由当前配置的视觉模型识别，请逐项人工核对后再交付")
    shutil.rmtree(tmp, ignore_errors=True)
    return {"name": rel, "kind": "pdf", "status": "ok", "rows": rows, "warnings": warnings[:10],
            "mapping": {}, "header_row": None, "header_text": "模型识别",
            "project": {"date": None}, "preview": [], "engine": "model"}


def _parse_image(path, rel, name):
    """图片统一交给当前配置的视觉模型（DeepSeek-V4.1-Flash 等），不再使用本地 OCR。"""
    try:
        from . import llm
        rows = llm.extract_items_multimodal(
            [{"kind": "image", "label": name, "path": path}], hint=name)
    except Exception as e:
        return {"name": rel, "kind": "image", "status": "error",
                "reason": f"模型识别失败：{e}", "rows": [], "warnings": [str(e)[:300]],
                "mapping": {}, "header_row": None}
    if not rows:
        return {"name": rel, "kind": "image", "status": "no_items",
                "reason": "模型未识别到物品清单（可能不是清单/表格，或模型未返回物品）",
                "rows": [], "warnings": [], "mapping": {}, "header_row": None}
    return {"name": rel, "kind": "image", "status": "ok", "rows": rows,
            "warnings": ["物品由当前配置的视觉模型识别，请逐项人工核对后再交付"][:10],
            "mapping": {}, "header_row": None, "header_text": "模型识别",
            "project": {"date": None}, "preview": [], "engine": "model"}


def _parse_file(entry):
    ext, rel, name = entry["ext"], entry["rel"], entry["name"]
    if ext in EXCEL_EXT:
        return _parse_excel(entry["path"], rel, name)
    if ext == ".pdf":
        return _parse_pdf(entry["path"], rel, name)
    if ext in IMAGE_EXT:
        return _parse_image(entry["path"], rel, name)
    return {"name": rel, "kind": ext.lstrip(".") or "other", "status": "ignored",
            "reason": "不支持的文件格式，已跳过", "rows": [], "warnings": [], "mapping": {},
            "header_row": None}


# ---------------------------------------------------------------- 合并
def _rows_signature(rows):
    c = collections.Counter()
    for r in rows:
        n = re.sub(r"\s+", "", str(r.get("name") or ""))
        if not n:
            continue
        try:
            q = float(r.get("qty") or 0)
        except (TypeError, ValueError):
            q = 0
        c[n] += max(1, int(round(q))) if q else 1
    return c


def _overlap_ratio(a, b):
    if not a or not b:
        return 0.0
    common = sum((a & b).values())
    return common / max(1, min(sum(a.values()), sum(b.values())))


def _parse_archive_raw(path, sheet=None):
    entries, tmpdir = extract_files(path)
    results = []
    try:
        entries = sorted(entries, key=lambda e: _priority(e["ext"], e["name"]))
        got_rows = False
        for entry in entries:
            if entry["ext"] in ARCHIVE_EXT:
                results.append({"name": entry["rel"], "kind": "archive", "status": "ignored",
                                "reason": "嵌套压缩包暂不自动展开，请先解压后上传", "rows": [],
                                "warnings": [], "mapping": {}, "header_row": None})
                continue
            # 已经在其他清单/表格里识别到物品时，合同/发票/验收单等低优先级 PDF/图片不再调用模型，省时间/费用
            if (got_rows and entry["ext"] in (".pdf",) + IMAGE_EXT
                    and _LOW_PRIORITY_RE.search(entry["name"])):
                results.append({"name": entry["rel"], "kind": entry["ext"].lstrip("."),
                                "status": "ignored",
                                "reason": "已从其他文件识别出物品，合同/发票/说明类文件未再调用模型解析",
                                "rows": [], "warnings": [], "mapping": {}, "header_row": None})
                continue
            try:
                info = _parse_file(entry)
            except Exception as e:
                info = {"name": entry["rel"], "kind": entry["ext"].lstrip("."), "status": "error",
                        "reason": f"解析失败：{type(e).__name__}: {e}", "rows": [], "warnings": [],
                        "mapping": {}, "header_row": None}
            info["_priority"] = _priority(entry["ext"], entry["name"])
            if info.get("rows") and info.get("status") == "ok":
                got_rows = True
            results.append(info)
    finally:
        if tmpdir:
            shutil.rmtree(tmpdir, ignore_errors=True)

    # 结构化文件优先；同名/同内容的高优先级结果先收，后面高度重复的跳过
    results.sort(key=lambda f: (0 if f["status"] == "ok" else 1, f.get("_priority", 9)))
    accepted, all_rows = [], []
    signatures = []
    for info in results:
        rows = info.get("rows") or []
        if info["status"] == "ok" and rows:
            sig = _rows_signature(rows)
            dup = None
            for acc, asig in signatures:
                if _overlap_ratio(sig, asig) >= 0.75:
                    dup = acc
                    break
            if dup:
                info["rows_count"] = len(rows)
                info["status"] = "skipped"
                info["reason"] = f"与「{dup}」物品内容重复（重合≥75%），已跳过"
                info["rows"] = []
                continue
            signatures.append((info["name"], sig))
            info["rows_count"] = len(rows)
            accepted.append(info)
            for r in rows:
                rr = dict(r)
                rr["_source"] = info["name"]
                all_rows.append(rr)
        elif info["status"] == "ok":
            info["status"] = "no_items"
    rows_out = all_rows
    warnings, project, sections, mapping, header_row = [], {}, [], {}, None
    for info in accepted:
        for w in info.get("warnings") or []:
            warnings.append(f"[{info['name']}] {w}")
        pj = info.get("project") or {}
        for k, v in pj.items():
            if v not in (None, "") and project.get(k) in (None, ""):
                project[k] = v
        if info.get("sections"):
            for s in info["sections"]:
                sections.append({"title": s["title"], "file": info["name"]})
        if not mapping and info.get("mapping"):
            mapping = info["mapping"]
        if header_row is None and info.get("header_row"):
            header_row = info["header_row"]
    project = {**{"user": None, "dept": None, "manager": None, "mgmt_dept": None,
                  "location": None, "date": None}, **project}
    files = []
    for info in results:
        entry = {k: v for k, v in info.items() if k not in ("rows", "_priority")}
        entry.setdefault("rows_count", len(info.get("rows") or []))
        files.append(entry)
    for info in results:
        info.pop("_priority", None)
    if not rows_out:
        warnings.append("压缩包内未识别到可入库的物品明细，请检查文件是否为清单，或查看各文件识别预览")
    return {"rows": rows_out, "project": project, "sections": sections, "mapping": mapping,
            "header_row": header_row, "warnings": warnings, "files": files}


def parse_any(path, sheet=None):
    """任意支持格式（xlsx/xls/pdf/图片/zip/rar）→ 统一的 parsed 结构。"""
    key = (os.path.abspath(path), os.stat(path).st_mtime_ns, os.stat(path).st_size, sheet)
    with _CACHE_LOCK:
        if key in _CACHE:
            return _CACHE[key]
    disk_path = _disk_cache_path(key)
    cached = _load_disk_cache(disk_path)
    if cached is not None:
        with _CACHE_LOCK:
            _CACHE[key] = cached
        return cached
    ext = _ext(path)
    if _is_archive(path):
        parsed = _parse_archive_raw(path, sheet=sheet)
        parsed["sheets"] = []
    elif ext in EXCEL_EXT:
        parsed = parse_input(path, sheet=sheet)
        base_name = os.path.basename(path)
        for r in parsed["rows"]:
            r["_source"] = base_name
        parsed["files"] = [{
            "name": base_name, "kind": "excel", "status": "ok",
            "rows_count": len(parsed["rows"]), "warnings": parsed.get("warnings", []),
            "mapping": parsed.get("mapping", {}), "header_row": parsed.get("header_row"),
        }]
        try:
            from openpyxl import load_workbook
            wb = load_workbook(path, read_only=True)
            parsed["sheets"] = wb.sheetnames
            wb.close()
        except Exception:
            parsed["sheets"] = []
    elif ext == ".pdf" or ext in IMAGE_EXT:
        info = _parse_file({"path": path, "rel": os.path.basename(path),
                            "name": os.path.basename(path), "ext": ext})
        pj = info.get("project") or {}
        parsed = {"rows": info.get("rows") or [], "project": {
            "user": None, "dept": None, "manager": None, "mgmt_dept": None,
            "location": None, "date": pj.get("date")}, "sections": [], "mapping": {},
            "header_row": None, "warnings": info.get("warnings") or [], "files": [{
                k: v for k, v in info.items() if k != "rows"}],
            "sheets": [], "preview": info.get("preview")}
        for r in parsed["rows"]:
            r["_source"] = os.path.basename(path)
    else:
        raise RuntimeError(f"不支持的文件格式：{ext or '未知'}（支持 xlsx/xls/pdf/图片/zip/rar）")
    with _CACHE_LOCK:
        _CACHE[key] = parsed
    if disk_path:
        _save_disk_cache(disk_path, parsed)
    return parsed
