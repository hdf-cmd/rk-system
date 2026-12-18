# -*- coding: utf-8 -*-
"""本地单机 Web 界面：上传资料/压缩包 → 解析核对 → 补全参数 → 生成信息卡 → 另存下载 → 可选学习。
纯标准库，无第三方依赖。启动：python -m rk_system.web  →  http://127.0.0.1:8765
"""
import datetime
import html
import io
import json
import os
import re
import shutil
import sys
import uuid
from http.server import HTTPServer, ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import parse_qs, urlparse

from . import config
from . import llm
from . import template_registry
from . import workbench
from .archive import parse_any
from .convert import ensure_xlsx
from .fill import fill_card
from . import pdf_tools
from .pipeline import dept_candidates, name_class_map, prepare_groups, section_class_map, unit_candidates
from .templates import card_template, gb_codes
from .validate import validate_card
from . import notify

PORT = int(os.environ.get("RK_PORT", "8765"))
JOBS = {}   # job_id -> {out_path, name}
UPLOAD_NAMES = {}   # path -> 原始文件名
UPLOAD_FILES = {}   # path -> {name, stem, size}
PARAM_KEYS = ("unit_kw", "project_code", "date", "dept", "use_dept", "manager", "user", "location")


def _parse_multipart(body, boundary):
    """极简 multipart 解析：返回 {name: (filename or None, bytes)}。"""
    parts = {}
    delim = b"--" + boundary.encode()
    for chunk in body.split(delim)[1:]:
        if chunk.startswith(b"--"):
            break
        chunk = chunk.lstrip(b"\r\n")
        head, _, data = chunk.partition(b"\r\n\r\n")
        data = data.rstrip(b"\r\n")
        m = re.search(rb'name="([^"]+)"(?:;\s*filename="([^"]*)")?', head)
        if not m:
            continue
        name = m.group(1).decode("utf-8", "replace")
        fname = m.group(2).decode("utf-8", "replace") if m.group(2) else None
        parts[name] = (fname or None, data)
    return parts


def _save_upload(data, fname):
    ext = os.path.splitext(fname or "")[1] or ".xlsx"
    p = os.path.join(config.OUT_DIR, f"upload_{uuid.uuid4().hex[:8]}{ext}")
    with open(p, "wb") as f:
        f.write(data)
    UPLOAD_NAMES[p] = os.path.splitext(os.path.basename(fname or "输入"))[0]
    UPLOAD_FILES[p] = {"name": os.path.basename(fname or "输入"),
                       "stem": os.path.splitext(os.path.basename(fname or "输入"))[0],
                       "size": len(data)}
    return p


def _discard_upload_if_unused(path):
    """工具处理成功后清理临时上传文件；仍被任何任务引用的文件不删。"""
    if not path or not os.path.basename(path).startswith("upload_"):
        return
    ap = os.path.abspath(path)
    try:
        for t in workbench._load().get("tasks", []):
            if os.path.abspath(t.get("upload_path") or "") == ap:
                return
            for f in t.get("generated_files") or []:
                if os.path.abspath(f.get("path") or "") == ap:
                    return
    except Exception:
        return
    try:
        if os.path.isfile(path):
            os.remove(path)
    except OSError:
        return
    UPLOAD_FILES.pop(path, None)
    UPLOAD_NAMES.pop(path, None)


def _normalize_cls_override(value):
    s = str(value or "").strip()
    if not s:
        return ""
    m = re.match(r"^([A-Za-z0-9]+)\s*-\s*(.+?)$", s)
    if not m:
        return None
    code, name = m.group(1), m.group(2).strip()
    g = gb_codes().get(code)
    if not g or g[0] != name or g[1] != "√":
        return None
    return f"{code}-{g[0]}"


APP_SETTINGS_FILE = os.path.join(config.OUT_DIR, "app_settings.json")
DEFAULT_APP_SETTINGS = {"theme": "light", "density": "comfortable",
                        "confirmDelete": True, "previewRows": 200}


def _sanitize_app_settings(raw):
    raw = raw if isinstance(raw, dict) else {}
    try:
        rows = int(raw.get("previewRows", DEFAULT_APP_SETTINGS["previewRows"]))
    except (TypeError, ValueError):
        rows = 200
    return {
        "theme": "dark" if raw.get("theme") == "dark" else "light",
        "density": "compact" if raw.get("density") == "compact" else "comfortable",
        "confirmDelete": bool(raw.get("confirmDelete", True)),
        "previewRows": max(50, min(2000, rows)),
    }


def _load_app_settings():
    if not os.path.exists(APP_SETTINGS_FILE):
        return None
    try:
        with open(APP_SETTINGS_FILE, encoding="utf-8") as f:
            return _sanitize_app_settings(json.load(f))
    except Exception:
        return None


def _save_app_settings(settings):
    tmp = APP_SETTINGS_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(_sanitize_app_settings(settings), f, ensure_ascii=False, indent=1)
    os.replace(tmp, APP_SETTINGS_FILE)


def _cleanup_task_files(task):
    out_root = os.path.abspath(config.OUT_DIR) + os.sep
    paths = [task.get("upload_path")]
    paths += [f.get("path") for f in (task.get("generated_files") or [])]
    if task.get("generated_path"):
        paths.append(task.get("generated_path"))
    for p in paths:
        if not p:
            continue
        ap = os.path.abspath(p)
        if ap.startswith(out_root) and os.path.isfile(ap):
            try:
                os.remove(ap)
            except OSError:
                pass
    pset = {os.path.abspath(x) for x in paths if x}
    for key, val in list(JOBS.items()):
        if os.path.abspath(val.get("out_path") or "") in pset:
            JOBS.pop(key, None)


def _serialize_parsed(parsed, prep, path, params, task=None, display_name=None):
    """统一的解析结果 JSON（/api/parse 与 /api/tasks/<id> 共用）；prep 为 prepare_groups 结果。"""
    if display_name:
        base = os.path.basename(path)
        for grp in prep.get("groups", []):
            for item in grp.get("preview", []):
                if item.get("source") == base:
                    item["source"] = display_name
        files = parsed.get("files") or []
        if len(files) == 1 and files[0].get("name") == base:
            files[0]["name"] = display_name
    rows = [{**r, "date": r["date"].isoformat() if r.get("date") else None}
            for r in parsed["rows"]]
    proj = {k: (v.isoformat() if hasattr(v, "isoformat") else v)
            for k, v in (parsed.get("project") or {}).items()}
    groups = []
    for g in prep.get("groups", []):
        groups.append({k: v for k, v in g.items()
                       if k not in ("rows", "columns", "required", "template_path",
                                    "template_sheet", "missing_full", "missing_entries")})
    out = {
        "path": path, "sheets": parsed.get("sheets", []), "rows": rows,
        "raw_count": len(parsed["rows"]), "items": prep.get("items", []),
        "groups": groups, "total_items": prep.get("total_items", len(prep.get("items", []))),
        "mapping": parsed.get("mapping", {}), "header_row": parsed.get("header_row"),
        "sections": parsed.get("sections", []), "project": proj,
        "warnings": parsed.get("warnings", []), "files": parsed.get("files", []),
        "missing": prep.get("missing", []), "missing_full": prep.get("missing_full", []),
        "missing_text": prep.get("missing_text", ""),
        "fee_rows": prep.get("fee_rows", []),
        "bundles": prep.get("bundles", []),
        "params": {k: v for k, v in (params or {}).items() if v not in (None, "")},
    }
    if task:
        out["task_id"] = task.get("id")
        out["task_name"] = task.get("name")
        out["task_sheet"] = task.get("sheet")
        out["params"] = task.get("params") or out["params"]
        out["generated_params"] = task.get("generated_params") or {}
        out["chat"] = task.get("chat") or []
        jobs = []
        for gf in task.get("generated_files") or []:
            if os.path.exists(gf.get("path") or ""):
                jobs.append({k: gf.get(k) for k in (
                    "id", "name", "template_id", "template_name", "rows", "missing",
                    "missing_text", "validation", "ai_fields")})
        if not jobs and task.get("generated_id") and os.path.exists(task.get("generated_path") or ""):
            jobs.append({"id": task["generated_id"], "name": task.get("generated_name"),
                         "rows": task.get("generated_rows"), "missing": task.get("missing") or [],
                         "template_id": "device", "template_name": "设备及家具资产信息卡"})
        out["last_jobs"] = jobs
        if jobs:
            out["last_job"] = jobs[0]
    return out


def _blank_task_payload(task):
    """空白对话（还没有上传文件）的加载结果。"""
    return {"task_id": task.get("id"), "task_sheet": None, "path": None, "sheets": [],
            "task_name": task.get("name"),
            "rows": [], "raw_count": 0, "items": [], "mapping": {}, "header_row": None,
            "sections": [], "project": {}, "warnings": [], "files": [], "missing": [],
            "missing_text": "", "params": task.get("params") or {},
            "chat": task.get("chat") or [], "last_job": None}


AI_SYSTEM = (
    "你是“入库信息卡自动回填系统”的工作台助手，服务对象是学校资产入库经办人。"
    "请完成两件事：1) 根据用户当前消息和任务上下文回答；2) 如果用户在“当前这条用户消息”里明确给出了本任务的项目参数"
    "（项目代码、日期、管理部门、使用部门、管理人、使用人、存放地点、单位），把这些值提取到 params；"
    "不要从上下文/历史消息推测或编造学校未提供的信息。"
    "只输出一个 JSON 对象，不要代码块、不要多余解释，格式："
    '{"reply":"给用户的简洁中文回答","params":{"project_code":null,"date":null,"dept":null,"use_dept":null,"manager":null,'
    '"user":null,"location":null,"unit_kw":null}}。'
    "reply 控制在 400 字以内、必要时用短列表，涉及国标分类/金额/日期等要提醒人工复核；"
    "params 没有提到的字段填 null；date 用 YYYY-MM-DD；项目代码用字符串（21 位或 4403）。"
)

AI_PARAM_KEYMAP = {
    "project_code": "project_code", "项目代码": "project_code",
    "date": "date", "日期": "date", "取得日期": "date", "验收日期": "date",
    "到货日期": "date", "取得/验收日期": "date",
    "dept": "dept", "管理部门": "dept", "部门": "dept",
    "use_dept": "use_dept", "使用部门": "use_dept",
    "manager": "manager", "管理人": "manager", "管理责任人": "manager",
    "user": "user", "使用人": "user",
    "location": "location", "存放地点": "location", "地点": "location",
    "unit_kw": "unit_kw", "单位": "unit_kw", "单位关键字": "unit_kw",
}


def _parse_ai_reply(reply):
    """模型回复解析：期望 {"reply":..., "params":{...}}；不是 JSON 时原样作为回复。"""
    raw = (reply or "").strip().replace("```json", "").replace("```JSON", "").replace("```", "").strip()
    start = next((i for i, ch in enumerate(raw) if ch == "{"), None)
    if start is not None:
        try:
            obj, _ = json.JSONDecoder().raw_decode(raw[start:])
            if isinstance(obj, dict) and any(k in obj for k in ("reply", "answer", "params")):
                text = obj.get("reply")
                if text is None:
                    text = obj.get("answer")
                if text is None:
                    text = raw
                pobj = obj.get("params")
                if not isinstance(pobj, dict) and any(k in obj for k in AI_PARAM_KEYMAP.values()):
                    pobj = obj
                params = {}
                if isinstance(pobj, dict):
                    from .parse_input import _to_date
                    for k, v in pobj.items():
                        field = AI_PARAM_KEYMAP.get(str(k).strip(), str(k).strip())
                        if field not in PARAM_KEYS or v in (None, "", "null", "None"):
                            continue
                        val = str(v).strip()
                        if field == "date":
                            d = _to_date(val)
                            if not d:
                                continue
                            val = d.isoformat()
                        elif field == "project_code":
                            val = val.replace(" ", "")
                            if val.endswith(".0"):
                                val = val[:-2]
                        if val:
                            params[field] = val
                return str(text).strip(), params
        except Exception:
            pass
    return raw, {}


def _task_context(task):
    """把当前任务压缩成给模型看的上下文（按名称汇总，避免提交几千行）。"""
    from collections import Counter
    parsed = parse_any(task["upload_path"], sheet=task.get("sheet"))
    params = task.get("params") or {}
    prep = prepare_groups(parsed, project_code=params.get("project_code") or None,
                          date=params.get("date") or None, dept=params.get("dept") or None, use_dept=params.get("use_dept") or None,
                          manager=params.get("manager") or None, user=params.get("user") or None,
                          location=params.get("location") or None, unit_name=params.get("unit_kw") or None,
                          item_overrides=task.get("item_overrides") or {},
                          field_overrides=task.get("field_overrides") or {})
    lines = [f"当前任务文件：{task.get('name')}",
              f"解析源表行数：{len(parsed.get('rows', []))}；合并后物品数：{prep.get('total_items', 0)}"]
    vals = {"project_code": params.get("project_code"), "date": params.get("date"),
            "dept": params.get("dept"), "use_dept": params.get("use_dept"),
            "manager": params.get("manager"),
            "location": params.get("location")}
    lines.append("单位关键字：" + (params.get("unit_kw") or "（未填）"))
    for key, label in (("project_code", "项目代码"), ("date", "日期"), ("dept", "管理部门"),
                       ("use_dept", "使用部门"), ("manager", "管理人"), ("location", "存放地点")):
        v = vals.get(key)
        lines.append(f"{label}：{v if v not in (None, '') else '（未填）'}")
    groups = prep.get("groups") or []
    if groups:
        lines.append("按模板分组：")
        for g in groups:
            lines.append(f"- {g.get('template_name') or '模板未判定'}：{g.get('item_count', 0)} 项，"
                         f"{g.get('row_count', 0)} 行" +
                         (f"，待补全 {len(g.get('missing') or [])} 项" if g.get("missing") else ""))
            if g.get("ai_fields"):
                lines.append("  AI提取字段（需人工复核）：" + "、".join(g["ai_fields"].keys()))
    if prep.get("fee_rows"):
        lines.append("非资产费用行（已平摊到资产原值）：" + "、".join(
            f"{s.get('name', '')} {s.get('amount') if s.get('amount') is not None else '金额缺失'} 元"
            for s in prep["fee_rows"]))
    if prep.get("missing_full"):
        lines.append("待补全：\n" + "\n".join(prep["missing_full"]))
    else:
        lines.append("待补全：无")
    counts = Counter(str(r.get("name") or "").strip() for r in parsed.get("rows", []))
    names = [(n, c) for n, c in counts.most_common() if n]
    if names:
        lines.append("物品（按名称汇总源表数量，前 60 个）：")
        for n, c in names[:60]:
            lines.append(f"- {n} ×{c}")
        if len(names) > 60:
            lines.append(f"……另有 {len(names) - 60} 个名称未列出")
    files = parsed.get("files") or []
    if files:
        lines.append("文件解析情况：")
        for f in files[:15]:
            lines.append(f"- {f.get('name')}：{f.get('status')}" +
                         (f"（{f.get('reason')}）" if f.get("reason") else ""))
    ctx = "\n".join(lines)
    return ctx[:7000]


PAGE = """<!doctype html><html lang="zh"><head><meta charset="utf-8">
<title>入库信息卡自动回填工作台</title>
<style>
body{font-family:system-ui,-apple-system,"Microsoft YaHei",sans-serif;margin:0;background:linear-gradient(180deg,#eef4fa 0,#f6f8fb 280px,#f6f8fb 100%);min-height:100vh;color:#253545}
header{background:linear-gradient(135deg,#103d62,#1d5f94);color:#fff;padding:17px 28px;font-size:19px;font-weight:700;letter-spacing:.2px;box-shadow:0 2px 12px rgba(15,60,97,.18);display:flex;align-items:center;flex-wrap:wrap;gap:6px 10px}
header .hint{color:#d8eaf8;font-size:12px;font-weight:400}
main{max-width:1180px;margin:20px auto;padding:0 16px}
.card{background:#fff;border:1px solid #e3ebf4;border-radius:12px;box-shadow:0 4px 16px rgba(23,60,97,.06);padding:20px 22px;margin-bottom:18px}
h2{font-size:16px;margin:0 0 14px;color:#173f63;font-weight:700}
label{display:inline-block;margin:7px 12px 7px 0;font-size:13px;color:#33475b}
input,select,textarea{border:1px solid #cfd9e4;border-radius:6px;background:#fff;padding:7px 9px;font-size:13px;color:#253545}
input:focus,select:focus,textarea:focus{outline:none;border-color:#2d6fa5;box-shadow:0 0 0 3px rgba(45,111,165,.12)}
button{padding:9px 16px;border:0;border-radius:7px;background:linear-gradient(180deg,#24689f,#1b5586);color:#fff;cursor:pointer;font-size:13.5px;font-weight:600;box-shadow:0 1px 3px rgba(20,60,100,.18);transition:background .15s,box-shadow .15s,transform .05s}
button:hover:not(:disabled){background:linear-gradient(180deg,#2a74ae,#1e5d91)}
button:active:not(:disabled){transform:translateY(1px)}
button.sec{background:#edf2f7;color:#40546a;border:1px solid #d6e0ea;box-shadow:none}
button.sec:hover:not(:disabled){background:#e2ebf4}
button:disabled{opacity:.45;cursor:not-allowed}
table{border-collapse:collapse;width:100%;font-size:12px;margin-top:10px}
th,td{border:1px solid #e5ecf3;padding:5px 7px;text-align:left;white-space:nowrap;max-width:300px;overflow:hidden;text-overflow:ellipsis}
th{background:#edf4fa;color:#34495e;font-weight:600}
.tag{display:inline-block;padding:2px 9px;border-radius:999px;font-size:12px;margin-right:6px;font-weight:500}
.ok{background:#e2f5e9;color:#137333}.warn{background:#fff4d6;color:#8a5a00}.err{background:#fde2e1;color:#b3261e}.muted{background:#eef2f6;color:#555}
ul{margin:6px 0 0 18px;padding:0;font-size:13px}
#log{font-size:12.5px;white-space:pre-wrap;background:#f8fafc;padding:11px;border-radius:8px;max-height:190px;overflow:auto;border:1px solid #e8eef5;color:#4a5c6e}
.row{display:flex;flex-wrap:wrap;gap:8px;align-items:center}
.hint{font-size:12px;color:#788999;line-height:1.5}
.drop{border:2px dashed #9fb6cc;border-radius:12px;padding:20px;text-align:center;background:linear-gradient(180deg,#f8fbff,#f1f8ff);cursor:pointer;transition:.15s}
.drop.hover{background:#e6f2ff;border-color:#1f4e79}
.tblwrap{max-height:480px;overflow:auto;margin-top:10px;border:1px solid #e5ecf3;border-radius:8px}
.tblwrap table{margin-top:0}
.tblwrap th{position:sticky;top:0;z-index:1}
pre.preview{white-space:pre-wrap;font-size:12px;background:#f7f8fa;padding:8px;max-height:220px;overflow:auto;border-radius:4px}
.missing{border-left:4px solid #e0a800;background:#fff9e6;padding:10px 12px;border-radius:8px;margin-top:10px}
.missing ul{max-height:220px;overflow:auto}
.copybtn{display:inline-block;margin-left:8px;padding:4px 10px;font-size:12px;background:#8a5a00;border-radius:4px;color:#fff;cursor:pointer}
button.small{padding:4px 10px;font-size:12px}
details summary{cursor:pointer;margin-top:10px;color:#1f4e79;font-size:13px}
main.workbench{max-width:1840px;display:grid;grid-template-columns:230px minmax(0,1fr) 360px;gap:18px;align-items:start;margin:18px auto;padding:0 24px}
.center{min-width:0}
.panel{background:#fff;border:1px solid #e3ebf4;border-radius:12px;box-shadow:0 4px 16px rgba(23,60,97,.06);padding:16px}
.panel h3{font-size:14px;margin:0 0 12px;padding-bottom:8px;border-bottom:1px solid #edf2f8;color:#173f63}
.side,.assistant{position:sticky;top:16px;max-height:calc(100vh - 32px);overflow:auto}
.tasklist{list-style:none;margin:8px 0 0;padding:0}
.tasklist li{position:relative;padding:10px 32px 10px 10px;border-radius:9px;cursor:pointer;border:1px solid #e3ebf4;margin-bottom:8px;font-size:12px;background:#f8fafc;transition:.12s}
.tasklist li:hover{background:#eef6ff;border-color:#b9d3ea}
.tasklist li.active{background:#e6f1ff;border-color:#2b6ca3;box-shadow:inset 3px 0 0 #2b6ca3}
.tasklist .tname{font-weight:600;display:block;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.tasklist .tmeta{color:#777;font-size:11px;display:block;margin-top:2px}
.tasklist .tacts{position:absolute;right:4px;top:6px;display:flex;gap:2px}
.tasklist .tacts button{width:22px;height:22px;padding:0;border:0;border-radius:50%;background:transparent;box-shadow:none;color:#9aa9b8;font-size:14px;font-weight:400;line-height:20px;cursor:pointer}
.tasklist .tacts .tedit:hover{background:#e2effb;color:#1f5f94}
.ctx-menu{position:fixed;display:none;z-index:10001;min-width:126px;padding:4px;background:#fff;border:1px solid #cfdbeb;border-radius:8px;box-shadow:0 8px 22px rgba(16,42,67,.2)}
.ctx-menu button{display:block;width:100%;padding:7px 12px;border:0;border-radius:5px;background:transparent;box-shadow:none;color:#243b52;font-size:12px;text-align:left;cursor:pointer}
.ctx-menu button:hover{background:#fde2e1;color:#b3261e}
.assistant .hint{line-height:1.5}
.setting{font-size:12px}
.setting label{display:block;margin:5px 0;font-size:12px}
.setting input[type=text],.setting input[type=password],.setting input[type=url],.setting select{width:100%;box-sizing:border-box;margin-top:2px}
.setting input[type=checkbox],.assistant input[type=checkbox]{width:auto;margin-right:4px}
.ai-log{background:#f7f9fc;border:1px solid #e3e6ea;border-radius:6px;padding:8px;max-height:320px;overflow:auto;font-size:12px;white-space:pre-wrap;margin-top:8px}
.ai-msg{margin:6px 0;padding:6px 8px;border-radius:6px;line-height:1.55}
.ai-user{background:#e8f2ff}
.ai-bot{background:#fff;border:1px solid #e3e6ea}
.ai-err{background:#fde2e1;color:#b3261e;padding:6px 8px;border-radius:6px;margin:6px 0}
.ai-note{background:#eef7ee;color:#137333;border:1px solid #cfe6d4;padding:6px 8px;border-radius:6px;margin:6px 0}
.ai-row{display:flex;gap:6px;margin-top:8px;align-items:flex-start;flex-wrap:wrap}
.ai-row textarea{flex:1;min-height:54px;border:1px solid #ccc;border-radius:4px;padding:6px;font:12px/1.5 system-ui,"Microsoft YaHei",sans-serif;resize:vertical}
.toolbox{border-top:1px solid #e3e6ea;margin-top:10px;padding-top:8px}
.toolbox summary{cursor:pointer;font-size:13px;color:#1f4e79;margin-bottom:6px}
.tool-row{margin:4px 0}
.tool-row input[type=file]{max-width:100%;font-size:12px;display:block;margin:3px 0}
.tool-label{font-size:12px;color:#555;display:block}
.tool-drop{border:1px dashed #9fb6cc;border-radius:6px;padding:5px 8px;background:#f7fbff}
.tool-drop.hover{background:#e8f3ff;border-color:#1f4e79}
@media(max-width:1320px){main.workbench{grid-template-columns:205px minmax(0,1fr) 330px;gap:14px;padding:0 16px}}
@media(max-width:1120px){main.workbench{grid-template-columns:1fr;padding:0 14px}.side,.assistant{position:static;max-height:none}}
.drop.uploaded{border-color:#2e7d32;background:#f1faf3}
#fname.uploaded{color:#137333;font-weight:600}
.busy-overlay{position:fixed;inset:0;background:rgba(15,35,55,.35);display:flex;align-items:center;justify-content:center;z-index:9999}
.busy-box{background:#fff;border-radius:10px;padding:24px 28px;min-width:320px;max-width:560px;box-shadow:0 10px 30px rgba(0,0,0,.25);text-align:center}
.spinner{width:36px;height:36px;border:4px solid #d7e4f1;border-top-color:#1f4e79;border-radius:50%;margin:0 auto 12px;animation:spin 1s linear infinite}
@keyframes spin{to{transform:rotate(360deg)}}
.progressbar{height:6px;background:#e8eef5;border-radius:4px;overflow:hidden;margin-top:14px}
.progressbar i{display:block;width:40%;height:100%;background:#1f4e79;animation:slide 1.2s ease-in-out infinite}
@keyframes slide{0%{margin-left:-40%}100%{margin-left:100%}}
.busy-title{font-size:17px;font-weight:700;color:#1f4e79}
.busy-file{font-size:12px;color:#666;margin-top:6px;word-break:break-all}
#card_preview{margin-top:10px}
#card_preview .tblwrap{max-height:520px}
#card_preview td.preview-empty{background:#fff8e1}
#card_preview td.preview-ai{background:#e3f2fd}
.tpl-group{border-left:3px solid #1f4e79;padding-left:10px;margin-top:10px}
header .settings-btn{margin-left:auto;background:rgba(255,255,255,.15);border:1px solid rgba(255,255,255,.35);color:#fff;box-shadow:none;padding:7px 14px;font-size:13px}
header .settings-btn:hover:not(:disabled){background:rgba(255,255,255,.25)}
.modal-mask{position:fixed;inset:0;background:rgba(10,25,40,.45);display:flex;align-items:flex-start;justify-content:center;z-index:10000;padding:40px 16px;overflow:auto}
.settings-modal{background:#fff;border:1px solid #dfe8f2;border-radius:14px;box-shadow:0 18px 60px rgba(5,25,45,.35);width:min(760px,100%);max-height:88vh;overflow:auto;padding:18px 20px}
.settings-head{display:flex;align-items:center;justify-content:space-between;margin-bottom:10px}
.settings-head h3{margin:0;font-size:18px;color:#173f63}
.settings-tabs{display:flex;gap:6px;border-bottom:1px solid #e3ebf4;margin-bottom:14px}
.settings-tab{background:transparent;color:#40546a;border:0;border-bottom:2px solid transparent;border-radius:0;box-shadow:none;padding:9px 14px;font-weight:600}
.settings-tab:hover{background:#f2f7fc}
.settings-tab.active{color:#1f5f94;border-bottom-color:#2b6ca3;background:transparent}
.settings-pane{padding:4px 2px}
.settings-group{border:1px solid #e5edf5;border-radius:10px;padding:12px 14px;margin-bottom:12px;background:#fbfdff}
.settings-group h4{margin:0 0 8px;font-size:13px;color:#173f63}
.settings-group label{display:block;margin:7px 0;font-size:13px}
.settings-group input[type=checkbox]{width:auto;margin-right:6px}
.settings-group select{min-width:150px}
.settings-pane #model_cfg{margin-top:0}
.settings-pane #model_cfg summary{margin-top:0}
body.compact main.workbench{gap:12px;margin:10px auto;padding:0 14px}
body.compact .card{padding:14px 16px;margin-bottom:12px}
body.compact .panel{padding:12px}
body.compact .tasklist li{padding:7px 26px 7px 8px;margin-bottom:5px}
body.compact .tblwrap{max-height:320px}
body.compact h2{font-size:15px;margin-bottom:10px}
body.compact .drop{padding:14px}
body.compact #log{max-height:150px}
body.dark{background:#0f1720;color:#dbe6f2}
body.dark header{background:linear-gradient(135deg,#0b2944,#15466f);box-shadow:0 2px 12px rgba(0,0,0,.35)}
body.dark .card,body.dark .panel{background:#16212c;border-color:#263646;box-shadow:0 4px 18px rgba(0,0,0,.28)}
body.dark h2,body.dark .panel h3,body.dark .settings-head h3,body.dark .settings-group h4,body.dark details summary,body.dark .toolbox summary{color:#9cc9ee}
body.dark .panel h3{border-bottom-color:#283b4d}
body.dark .hint,body.dark .tasklist .tmeta{color:#93a6b8}
body.dark label{color:#c5d3e1}
body.dark input,body.dark select,body.dark textarea{background:#0f1922;border-color:#314559;color:#dbe6f2}
body.dark input:focus,body.dark select:focus,body.dark textarea:focus{border-color:#5ba4d8;box-shadow:0 0 0 3px rgba(91,164,216,.12)}
body.dark button.sec{background:#233344;color:#d0dbe7;border-color:#354c60}
body.dark button.sec:hover:not(:disabled){background:#2c4054}
body.dark .tasklist li{background:#111c26;border-color:#263646}
body.dark .tasklist li:hover{background:#1a2a39;border-color:#36536d}
body.dark .tasklist li.active{background:#19344d;border-color:#4c8fc7;box-shadow:inset 3px 0 0 #4c8fc7}
body.dark .tasklist .tacts button{color:#73879a}
body.dark .tasklist .tedit:hover{background:#17324a;color:#8fc4ec}
body.dark .drop,body.dark .tool-drop{background:#0f1d2a;border-color:#36536d}
body.dark .drop.hover,body.dark .tool-drop.hover{background:#17324a;border-color:#6db2e5}
body.dark .tblwrap{border-color:#2b3d50}
body.dark th,body.dark td{border-color:#2b3d50}
body.dark th{background:#1d2c3a;color:#c7d8e8}
body.dark .tblwrap table{background:#111c26}
body.dark #log{background:#0f1922;border-color:#273746;color:#b8c9d9}
body.dark .ai-log{background:#101c27;border-color:#283b4d;color:#dbe6f2}
body.dark .ai-user{background:#17324a}
body.dark .ai-bot{background:#13212e;border-color:#2b3e51}
body.dark .ai-err{background:#4a1f1f;color:#ffb4ab}
body.dark .ai-note{background:#123326;color:#9be0b4;border-color:#245c42}
body.dark .missing{background:#3a2e12;border-left-color:#d8a800;color:#f0e2b8}
body.dark .tag.ok{background:#1d4031;color:#a8e6c0}
body.dark .tag.warn{background:#463818;color:#ffd98a}
body.dark .tag.err{background:#4b1e1e;color:#ffb4ab}
body.dark .tag.muted{background:#243342;color:#b3c5d6}
body.dark #card_preview td.preview-empty{background:#3a2e12}
body.dark #card_preview td.preview-ai{background:#173b57}
body.dark .tpl-group{border-left-color:#3c7fb3}
body.dark .busy-box{background:#16212c;color:#dbe6f2}
body.dark .busy-title{color:#9cc9ee}
body.dark .settings-modal{background:#16212c;border-color:#2b3d50}
body.dark .settings-tabs{border-bottom-color:#283b4d}
body.dark .settings-tab{color:#c5d3e1}
body.dark .settings-tab:hover{background:#1b2a38}
body.dark .settings-tab.active{color:#9cc9ee;border-bottom-color:#5ba4d8}
body.dark .settings-group{background:#111c26;border-color:#283b4d}
body.dark .ctx-menu{background:#16212c;border-color:#2b3d50}
body.dark .ctx-menu button{color:#dbe6f2}
body.dark .ctx-menu button:hover{background:#4a2626;color:#ffb4ab}
</style></head><body>
<header>入库信息卡自动回填工作台<span class="hint" style="margin-left:4px">多模板拆分 · 分类判断 · 本机保存</span>
  <button class="settings-btn" type="button" onclick="openSettings()">设置</button></header>
<main class="workbench">
<aside class="panel side">
  <h3>对话 / 任务</h3>
  <button class="small" onclick="newTask()">＋ 新开对话</button>
  <input id="task_search" type="search" placeholder="搜索名称/单位…" oninput="onTaskFilterChange()" style="width:100%;margin-top:8px">
  <div class="row" style="margin-top:6px;gap:4px">
    <select id="task_status_filter" onchange="onTaskFilterChange()" style="flex:1;min-width:80px;font-size:12px">
      <option value="">全部状态</option><option value="new">待上传</option><option value="parsed">已解析</option><option value="generated">已生成</option>
    </select>
    <button class="small sec" type="button" onclick="exportTasks()">导出备份</button>
  </div>
  <ul id="task_list" class="tasklist"><li class="hint" style="background:none;cursor:default">暂无对话，拖入资料开始</li></ul>
  <div class="hint" style="margin-top:8px">点击对话加载；在对话上点右键可删除；✎ 重命名</div>
</aside>
<div id="task_ctx_menu" class="ctx-menu" role="menu" oncontextmenu="event.preventDefault();event.stopPropagation()">
  <button type="button" role="menuitem" onclick="contextDeleteTask()">删除对话</button>
</div>
<section class="center">
<div class="card"><h2>① 上传学校资料：压缩包 / 清单 / PDF / 图片</h2>
  <div id="dropzone" class="drop">
    <div id="drop_text"><b>把压缩包或清单拖到这里</b>（支持企业微信直接拖入），或点击选择文件</div>
    <div class="hint" id="fname" style="margin-top:6px">支持 zip / rar（xlsx 本地解析；pdf/图片由 DeepSeek 视觉模型统一识别，不使用 OCR）</div>
  </div>
  <input type="file" id="file" accept=".xlsx,.xls,.pdf,.png,.jpg,.jpeg,.bmp,.webp,.tif,.tiff,.zip,.rar" style="display:none">
  <div class="row" style="margin-top:10px">
    <label>工作表 <select id="sheet"><option value="">（自动选第一个工作表）</option></select></label>
    <button onclick="parseFile()">解析预览</button>
    <span class="hint">有表头/无表头均可；自动识别 名称/规格/单位/数量/单价/总价/分类 等列；名称/规格/单位/单价相同的物品会自动合并数量</span>
  </div>
  <div id="parse_info" style="margin-top:10px"></div>
  <div id="missing_info"></div>
  <div id="preview_wrap"></div>
</div>

<div class="card"><h2>② 项目参数（单位、项目代码、部门、日期、存放地点）</h2>
  <label>单位关键字 <input id="unit_kw" placeholder="如：马田小学" oninput="queryUnits()"></label>
  <div id="units" class="hint">输入单位名后，列出历史用过的项目代码（候选，默认 Top1）</div>
  <label><span class="hint">待补全时推送到企微群机器人（需先设置环境变量 RK_WEBHOOK）</span></label>
  <div style="margin-top:8px">
  <label>项目代码 <input id="project_code" placeholder="21 位 或 4403"></label>
  <label>取得/验收日期 <input id="date" type="date"></label>
  <label>管理部门 <input id="dept"></label>
  <label>使用部门 <input id="use_dept" placeholder="留空同管理部门"></label>
  <label>管理人 <input id="manager"></label>
  <label>使用人 <input id="user" placeholder="公用"></label>
  <label>存放地点 <input id="location"></label>
  <span id="depts" class="hint"></span><span id="params_status" class="hint"></span></div>
  <div class="row" style="margin-top:4px"><button class="small sec" type="button" onclick="focusAiParams()">AI帮我填参数</button><span class="hint">会打开右侧聊天框的参数模板，补充后点发送</span></div>
  <div class="hint" style="margin-top:4px">填写提示：项目代码来自单位台账或学校提供；日期/管理部门/使用部门/管理人/存放地点由学校确认；使用部门留空时默认同管理部门；使用人一般填“公用”。也可以把了解到的信息直接发给右侧 AI 助手，让它填入这些输入框。</div>
  <div class="hint" style="margin-top:4px">资产分类标准清单（国标2022，仅末级分类）：<a href="/files/classification.xlsx" target="_blank">下载资产分类清单.xlsx</a></div></div>

<div class="card"><h2>③ 生成信息卡（复制原模板回填，样式不变）</h2>
  <div class="row"><button onclick="previewCard()" id="preview_btn">预览信息卡（未生成文件）</button><button onclick="generate()" id="gen_btn">生成</button><button class="sec" onclick="downloadLast()" id="dl_btn" disabled>下载信息卡（另存为…）</button>
  <span class="hint">先预览核对；生成后才能下载；多模板时在下方逐张下载</span></div>
  <div id="gen_result" style="margin-top:12px"></div>
  <div id="card_preview"></div></div>

<div class="card"><div id="log"></div></div>
</section>
<aside class="panel assistant">
  <h3>AI 助手 · 模型</h3>
  <div id="ai_task_label" class="hint" style="margin-bottom:6px">当前对话：未选择</div>
  <div id="model_status" class="hint">加载模型设置…</div>
  <div class="row" style="margin-top:6px">
    <button class="small sec" type="button" onclick="openSettings('model')">模型设置</button>
    <button class="small sec" type="button" onclick="openSettings('general')">通用设置</button>
  </div>
  <div class="row" style="flex-wrap:wrap;margin-top:8px">
    <button class="small sec" type="button" onclick="aiQuick('analyze')">分析当前任务</button>
    <button class="small sec" type="button" onclick="aiQuick('missing')">起草缺项通知</button>
    <button class="small sec" type="button" onclick="clearAi()">一键清空本对话聊天</button>
  </div>
  <label style="display:block;font-size:12px;margin:6px 0"><input type="checkbox" id="ai_ctx" checked> 附带当前任务上下文</label>
  <div id="ai_log" class="ai-log"><div class="hint">暂无聊天记录</div></div>
  <div class="ai-row"><textarea id="ai_input" placeholder="输入问题，或直接告诉它需要补的项目参数…"></textarea></div>
  <div class="ai-row"><button type="button" onclick="sendAi()">发送</button><span id="ai_status" class="hint"></span></div>
  <div class="toolbox">
    <details id="side_tools" open>
      <summary><b>PDF / 图片工具</b></summary>
      <div class="tool-row"><label class="tool-label">PDF 转图片 / PDF 识别文字</label>
        <div class="tool-drop" id="pdf2img_drop"><input type="file" id="pdf2img_file" accept=".pdf">
          <div class="hint" id="pdf2img_drop_text">也可以把 PDF 拖到这里</div></div>
        <label style="display:inline-block;margin:5px 8px 3px 0;font-size:12px">页码 <input id="pdf2img_pages" placeholder="留空=全部，如 1-3,5" style="width:130px;font-size:12px"></label>
        <label style="display:inline-block;margin:3px 0;font-size:12px">清晰度 <select id="pdf2img_dpi" style="font-size:12px"><option value="100">100dpi</option><option value="150" selected>150dpi</option><option value="200">200dpi</option><option value="300">300dpi</option></select></label>
        <div class="row" style="margin-top:4px"><button class="small" type="button" onclick="pdfToImages()">转换</button>
          <button class="small sec" type="button" onclick="ocrPdf()">识别PDF文字</button></div>
      </div>
      <div id="pdf2img_msg" class="hint"></div>
      <div class="tool-row" style="margin-top:8px"><label class="tool-label">图片识别文字（可多选）</label>
        <div class="tool-drop" id="imgocr_drop"><input type="file" id="imgocr_file" accept=".png,.jpg,.jpeg,.bmp,.webp,.tif,.tiff" multiple>
          <div class="hint" id="imgocr_drop_text">也可以把图片拖到这里</div></div>
        <button class="small" type="button" onclick="ocrImage()">识别</button>
      </div>
      <div id="imgocr_msg" class="hint"></div>
      <textarea id="imgocr_text" placeholder="识别结果会显示在这里" style="width:100%;min-height:80px;margin-top:4px"></textarea>
      <div class="row" style="margin-top:4px"><button class="small sec" type="button" onclick="copyOcrText()">一键复制识别文字</button>
        <button class="small sec" type="button" onclick="downloadOcrText()">导出TXT</button></div>
    </details>
  </div>
</aside>
</main>
<div id="busy" class="busy-overlay" style="display:none">
  <div class="busy-box">
    <div class="spinner"></div>
    <div id="busy_title" class="busy-title">正在上传资料…</div>
    <div id="busy_file" class="busy-file"></div>
    <div class="progressbar"><i></i></div>
  </div>
</div>
<div id="settings_modal" class="modal-mask" style="display:none">
  <div class="settings-modal" role="dialog" aria-modal="true" aria-label="设置">
    <div class="settings-head"><h3>设置</h3><button class="small sec" type="button" onclick="closeSettings()">关闭</button></div>
    <div class="settings-tabs">
      <button class="settings-tab active" id="settings_tab_general" type="button" onclick="settingsTab('general')">通用设置</button>
      <button class="settings-tab" id="settings_tab_model" type="button" onclick="settingsTab('model')">模型设置</button>
      <button class="settings-tab" id="settings_tab_templates" type="button" onclick="settingsTab('templates')">模板管理</button>
    </div>
    <div id="settings_general" class="settings-pane">
      <div class="settings-group"><h4>外观</h4>
        <label>界面主题 <select id="set_theme" onchange="saveGeneralSettings()"><option value="light">浅色</option><option value="dark">深色</option></select></label>
        <label>界面密度 <select id="set_density" onchange="saveGeneralSettings()"><option value="comfortable">舒适</option><option value="compact">紧凑</option></select></label>
      </div>
      <div class="settings-group"><h4>操作习惯</h4>
        <label><input type="checkbox" id="set_confirm_delete" onchange="saveGeneralSettings()"> 删除对话前先确认</label>
        <label>信息卡预览每组最多显示 <input type="number" id="set_preview_rows" min="50" max="2000" step="50" style="width:90px" onchange="saveGeneralSettings()"> 行</label>
      </div>
      <div class="row" style="margin-top:12px"><button class="small sec" type="button" onclick="resetGeneralSettings()">恢复默认设置</button><span id="settings_msg" class="hint"></span></div>
    </div>
    <div id="settings_model" class="settings-pane" style="display:none">
      <details id="model_cfg" open>
        <summary>模型方案与连接</summary>
        <div class="setting">
          <label>模型方案 <select id="model_profile" onchange="pickProfile()"></select></label>
          <button class="small sec" type="button" onclick="addModel()">＋ 新增模型</button>
          <label>Base URL <input id="model_url" type="text" placeholder="https://api.deepseek.com"></label>
          <label>模型名 <input id="model_name" type="text" placeholder="deepseek-chat"></label>
          <label>API Key <input id="model_key" type="password" placeholder="留空表示保持已保存的 Key"></label>
          <label><input type="checkbox" id="model_cloud"> 允许把当前任务内容发送到该模型（云端）</label>
          <div class="row"><button class="small" type="button" onclick="saveModel()">保存</button>
            <button class="small sec" type="button" onclick="testModel()">测试连接</button>
            <span id="model_msg" class="hint"></span></div>
        </div>
      </details>
    </div>
    <div id="settings_templates" class="settings-pane" style="display:none">
      <div class="settings-group"><h4>模板状态与分类路由</h4><div id="template_manager_list" class="hint">加载模板中…</div></div>
      <div class="settings-group"><h4>上传/替换模板</h4>
        <label>要替换的模板 <select id="template_upload_id"></select></label>
        <label>模板文件（xlsx）<input type="file" id="template_upload_file" accept=".xlsx"></label>
        <div class="row"><button class="small" type="button" onclick="uploadTemplate()">上传并替换</button><span id="template_msg" class="hint"></span></div>
        <div class="hint">上传文件需与原模板的主工作表名称一致；校验通过后保存到 templates_fixed/ 并立即生效。不可用模板会提示上传补充。</div>
      </div>
    </div>
  </div>
</div>
<div id="override_modal" class="modal-mask" style="display:none">
  <div class="settings-modal" style="width:min(620px,100%)">
    <div class="settings-head"><h3>人工修正</h3><button class="small sec" type="button" onclick="closeOverride()">关闭</button></div>
    <div class="settings-group">
      <div id="override_item_name" class="hint"></div>
      <label>资产分类 <input id="override_cls" placeholder="编码-名称，如 A05020199-其他厨卫用具"></label>
      <label>套用模板 <select id="override_template"><option value="">按资产分类自动判断</option></select></label>
      <div class="row" style="margin-top:10px"><button type="button" onclick="saveItemOverride()">保存修正</button>
        <button class="small sec" type="button" onclick="clearItemOverride()">清除此物品修正</button></div>
      <div id="override_msg" class="hint"></div>
    </div>
  </div>
</div>
<div id="ai_review_modal" class="modal-mask" style="display:none">
  <div class="settings-modal" style="width:min(920px,100%)">
    <div class="settings-head"><h3>复核 AI 提取字段</h3><button class="small sec" type="button" onclick="closeAiReview()">取消</button></div>
    <div id="ai_review_body"></div>
    <div class="row" style="margin-top:10px"><button type="button" onclick="saveAiReview()">保存并确认复核</button><span id="ai_review_msg" class="hint"></span></div>
  </div>
</div>
<script>
let uploadPath=null, lastJob=null, lastJobs=[], droppedFile=null, lastMissingText='';
let toolFiles={pdf:null, ocr:[]};
let allTasks=[];
let paramSaveTimer=null;
let previewItemRegistry=[];
let lastCardPreview=null;
let currentOverrideKey=null;
let templateOptions=null;
let taskMenuId=null;
let generatedParams=null;
let currentTaskId=null, modelCfg=null, currentProfileId=null, isBlankSession=false;
let uploadedPath=null, uploadedName=null, uploadedSize=0, uploadPromise=null;
const DEFAULT_SETTINGS={theme:'light',density:'comfortable',confirmDelete:true,previewRows:200};
let appSettings=(()=>{try{return Object.assign({},DEFAULT_SETTINGS,JSON.parse(localStorage.getItem('rk_settings_v1')||'{}'));}catch(e){return Object.assign({},DEFAULT_SETTINGS);}})();
function applySettings(){
  document.body.classList.toggle('dark',appSettings.theme==='dark');
  document.body.classList.toggle('compact',appSettings.density==='compact');
  const t=document.getElementById('set_theme');if(t)t.value=appSettings.theme==='dark'?'dark':'light';
  const d=document.getElementById('set_density');if(d)d.value=appSettings.density==='compact'?'compact':'comfortable';
  const c=document.getElementById('set_confirm_delete');if(c)c.checked=!!appSettings.confirmDelete;
  const r=document.getElementById('set_preview_rows');if(r)r.value=Math.max(50,Math.min(2000,Number(appSettings.previewRows)||200));
}
function loadGeneralControls(){applySettings();}
async function loadAppSettings(){
  try{
    const r=await getJSON('/api/settings');
    if(r.settings){
      appSettings=Object.assign({},DEFAULT_SETTINGS,r.settings);
      localStorage.setItem('rk_settings_v1',JSON.stringify(appSettings));
      applySettings();
    }else{
      await postJSON('/api/settings',{settings:appSettings});
    }
  }catch(e){/* 使用浏览器本地设置兜底 */}
}
function saveGeneralSettings(){
  appSettings.theme=document.getElementById('set_theme').value==='dark'?'dark':'light';
  appSettings.density=document.getElementById('set_density').value==='compact'?'compact':'comfortable';
  appSettings.confirmDelete=!!document.getElementById('set_confirm_delete').checked;
  let rows=parseInt(document.getElementById('set_preview_rows').value,10);
  if(!Number.isFinite(rows))rows=200;
  appSettings.previewRows=Math.max(50,Math.min(2000,rows));
  localStorage.setItem('rk_settings_v1',JSON.stringify(appSettings));
  applySettings();
  const msg=document.getElementById('settings_msg');if(msg)msg.textContent='设置已保存';
  postJSON('/api/settings',{settings:appSettings}).catch(e=>{
    if(msg)msg.textContent='设置已保存到本机浏览器，配置文件同步失败：'+e.message;
  });
}
function resetGeneralSettings(){
  appSettings=Object.assign({},DEFAULT_SETTINGS);
  localStorage.setItem('rk_settings_v1',JSON.stringify(appSettings));
  applySettings();
  const msg=document.getElementById('settings_msg');if(msg)msg.textContent='已恢复默认设置';
  postJSON('/api/settings',{settings:appSettings}).catch(e=>{
    if(msg)msg.textContent='已恢复默认（配置文件同步失败：'+e.message+'）';
  });
}
function openSettings(tab){
  loadGeneralControls();
  document.getElementById('settings_modal').style.display='flex';
  const msg=document.getElementById('settings_msg');if(msg)msg.textContent='';
  settingsTab(tab||'general');
}
function closeSettings(){document.getElementById('settings_modal').style.display='none';}
function settingsTab(tab){
  tab=tab||'general';
  const isGeneral=tab==='general',isModel=tab==='model',isTemplates=tab==='templates';
  document.getElementById('settings_general').style.display=isGeneral?'':'none';
  document.getElementById('settings_model').style.display=isModel?'':'none';
  document.getElementById('settings_templates').style.display=isTemplates?'':'none';
  document.getElementById('settings_tab_general').classList.toggle('active',isGeneral);
  document.getElementById('settings_tab_model').classList.toggle('active',isModel);
  document.getElementById('settings_tab_templates').classList.toggle('active',isTemplates);
  if(isTemplates)loadTemplateManager();
}
const log=(s)=>{const el=document.getElementById('log');el.textContent+=s+'\\n';el.scrollTop=el.scrollHeight;};
const esc=(s)=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
async function post(url,form){const r=await fetch(url,{method:'POST',body:form});let j;try{j=await r.json();}catch(e){throw new Error('服务返回异常（'+r.status+'）');}if(!r.ok)throw new Error(j.error||('请求失败（'+r.status+'）'));return j;}
async function getJSON(url){const r=await fetch(url);let j;try{j=await r.json();}catch(e){throw new Error('服务返回异常（'+r.status+'）');}if(!r.ok)throw new Error(j.error||('请求失败（'+r.status+'）'));return j;}
async function postJSON(url,payload){const r=await fetch(url,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(payload||{})});let j;try{j=await r.json();}catch(e){throw new Error('服务返回异常（'+r.status+'）');}if(!r.ok)throw new Error(j.error||('请求失败（'+r.status+'）'));return j;}
function fmtSize(n){n=Number(n)||0;return n>=1048576?(n/1048576).toFixed(1)+' MB':Math.max(1,Math.round(n/1024))+' KB';}
function busyShow(title,file){
  document.getElementById('busy_title').textContent=title||'处理中…';
  document.getElementById('busy_file').textContent=file||'';
  document.getElementById('busy').style.display='flex';
}
function busyHide(){document.getElementById('busy').style.display='none';}
function setUploadedUI(name,size){
  const el=document.getElementById('fname');
  if(name){el.textContent='已上传：'+name+'（'+fmtSize(size)+'）';el.classList.add('uploaded');document.getElementById('dropzone').classList.add('uploaded');}
  else {el.classList.remove('uploaded');document.getElementById('dropzone').classList.remove('uploaded');}
}
function setFile(f){
  if(!f){return;}
  if(f!==droppedFile){
    // 新文件：清空上一个任务的上下文与参数，避免把旧项目参数套到新文件
    uploadPath=null; if(!isBlankSession)currentTaskId=null; lastJob=null; lastJobs=[]; generatedParams=null; lastMissingText='';
    uploadedPath=null;uploadedName=null;uploadedSize=0;uploadPromise=null;
    for(const id of ['project_code','date','dept','manager','user','location']){const el=document.getElementById(id);if(el)el.value='';}
    document.getElementById('gen_result').innerHTML='';
    document.getElementById('card_preview').innerHTML='';
    document.getElementById('preview_wrap').innerHTML='';
    document.getElementById('missing_info').innerHTML='';
    document.getElementById('parse_info').innerHTML='';
    syncDownloadBtn();
    const sel=document.getElementById('sheet');
    if(sel){sel.innerHTML='<option value="">（自动选第一个工作表）</option>';sel.disabled=false;}
  }
  droppedFile=f;
  setUploadedUI(null);
  document.getElementById('fname').textContent='待上传：'+f.name+'（'+fmtSize(f.size)+'）';
  log('选择文件：'+f.name);
}
async function ensureUpload(f){
  if(!f)return uploadedPath;
  if(uploadedPath && droppedFile===f)return uploadedPath;
  if(uploadPromise)return uploadPromise;
  busyShow('正在上传资料…', f.name);
  const fd=new FormData();fd.append('file',f);
  uploadPromise=(async()=>{
    try{
      const r=await post('/api/upload',fd);
      if(droppedFile!==f)throw new Error('文件已更换，请重新选择');
      uploadedPath=r.path;uploadedName=r.name;uploadedSize=r.size;
      setUploadedUI(r.name,r.size);
      log('已上传：'+r.name+'（'+fmtSize(r.size)+'）');
      return r.path;
    }finally{uploadPromise=null;busyHide();}
  })();
  return uploadPromise;
}
async function onFilePicked(){
  const f=document.getElementById('file').files[0];
  if(!f)return;
  setFile(f);
  try{
    await ensureUpload(f);
    document.getElementById('parse_info').innerHTML='<span class="tag ok">已上传</span><span class="hint"> 点击“解析预览”开始识别</span>';
  }catch(e){log('上传失败：'+e.message);alert('上传失败：'+e.message);}
}
function info(o){
  if(o&&(o.date||o.dept||o.manager||o.mgmt_dept||o.location)){
    return `<div class="hint" style="margin-top:6px">从资料中识别到：使用部门=${esc(o.dept||'-')} 管理部门=${esc(o.mgmt_dept||'-')} 管理人=${esc(o.manager||'-')} 存放地点=${esc(o.location||'-')} 日期=${esc(o.date||'-')}</div>`;
  }
  return '';
}
function tags(list){return list.map(x=>`<span class="tag warn">${esc(x)}</span>`).join('');}
function table(rows,cols){let h='<table><tr>'+cols.map(c=>`<th>${esc(c)}</th>`).join('')+'</tr>';
 for(const r of rows){h+='<tr>'+cols.map(c=>`<td>${esc(r[c]??'')}</td>`).join('')+'</tr>';}return h+'</table>';}
function itemsTable(items){
  if(!items||!items.length)return '<div class="hint">未识别到物品行</div>';
  let h='<div class="tblwrap"><table><tr>';
  const cols=['序号','来源文件','资产名称','规格型号','品牌','数量','单位','原值（元）','资产分类','缺失','修正'];
  h+=cols.map(c=>`<th>${c}</th>`).join('')+'</tr>';
  items.forEach((it,i)=>{
    const miss=(it.missing&&it.missing.length)?`<span class="tag warn" title="${esc(it.missing.join('、'))}">${esc(it.missing.join('、'))}</span>`:'<span class="tag ok">完整</span>';
    h+='<tr>'+
      `<td>${i+1}</td><td title="${esc(it.source||'')}">${esc(it.source||'-')}</td>`+
      `<td title="${esc(it.name||'')}">${esc(it.name||'')}</td>`+
      `<td title="${esc(it.spec||'')}">${esc(it.spec||'')}</td>`+
      `<td>${esc(it.brand||'')}</td><td>${esc(it.qty??'')}</td>`+
      `<td>${esc(it.unit||'')}</td><td>${it.value==null?'':esc(it.value)}</td>`+
      `<td title="${esc(it.cls||'')}">${esc(it.cls||'待判定')}</td><td>${miss}</td>`+
      `<td>${it.key?`<button class="small sec" type="button" onclick="editItemOverride('${esc(it.key)}')">修正</button>`:''}</td></tr>`;
  });
  return h+'</table></div>';
}
function itemsGroupBlock(g){
  const name=g.template_name||'待判定模板';
  const itemsG=g.preview||[];
  const aiCount=Object.values(g.ai_fields||{}).reduce((a,x)=>a+(Array.isArray(x)?x.length:0),0);
  const needUpload=!!(g.template_id && !g.available && g.error);
  let h=`<div class="tpl-group"><div class="row" style="margin-top:8px"><b>${esc(name)}</b>`+
    `<span class="tag ${g.template_id===null?'warn':'ok'}">${g.item_count??itemsG.length} 项</span>`+
    (g.row_count!==undefined?`<span class="tag muted">信息卡 ${g.row_count} 行</span>`:'')+
    (aiCount?`<span class="tag warn">AI提取待复核 ${aiCount}</span>`:'')+
    ((!g.available&&g.error)?`<span class="tag err" title="${esc(g.error)}">模板不可用</span>`:'')+
    (needUpload?`<button class="small sec" type="button" onclick="openSettings('templates')">补充模板</button>`:'')+'</div>';
  if(g.error)h+=`<div class="hint" style="color:#b3261e">${esc(g.error)}</div>`;
  return h+itemsTable(itemsG)+'</div>';
}
function filesBlock(r){
  const files=r.files||[];
  if(!files.length)return '';
  const status={'ok':'已识别','no_items':'无物品','skipped':'已跳过','error':'失败','ignored':'忽略'};
  let h=`<details><summary>文件解析情况（${files.length} 个文件）</summary><table><tr><th>文件</th><th>格式</th><th>状态</th><th>说明 / 警告</th></tr>`;
  for(const f of files){
    if(f.status!=='ok'&&f.status!=='no_items'&&f.status!=='ignored')continue;
    const st=status[f.status]||f.status||'';
    const cls=f.status==='ok'?'ok':(f.status==='error'?'err':(f.status==='ignored'?'muted':'warn'));
    let note=esc(f.reason||'');
    if(f.warnings&&f.warnings.length)note+='<ul>'+f.warnings.slice(0,6).map(w=>`<li>${esc(w)}</li>`).join('')+'</ul>';
    if(f.preview&&f.preview.length)note+=`<details><summary>识别文本预览</summary><pre class="preview">${esc(f.preview.join('\\n'))}</pre></details>`;
    h+=`<tr><td title="${esc(f.name||'')}">${esc(f.name||'')}</td><td>${esc(f.kind||'')}</td><td><span class="tag ${cls}">${esc(st)}</span></td><td style="white-space:normal">${note}</td></tr>`;
  }
  // skipped/ignored 文件也在说明里保留（上面 continue 会把 skipped 藏掉，改为单独列出）
  for(const f of files){
    if(f.status==='ok'||f.status==='no_items'||f.status==='ignored')continue;
    const st=status[f.status]||f.status||'';
    const cls=f.status==='error'?'err':'muted';
    h+=`<tr><td title="${esc(f.name||'')}">${esc(f.name||'')}</td><td>${esc(f.kind||'')}</td><td><span class="tag ${cls}">${esc(st)}</span></td><td style="white-space:normal">${esc(f.reason||'')}</td></tr>`;
  }
  return h+'</table></details>';
}
function missingBlock(missing,text){
  if(!missing||!missing.length)return '';
  lastMissingText=text||missing.join('\\n');
  return `<div class="missing"><b>待补全 ${missing.length} 项</b><span class="copybtn" onclick="copyMissing(this)">一键复制</span><ul>${missing.map(m=>`<li>${esc(m)}</li>`).join('')}</ul></div>`;
}
async function copyMissing(btn){
  if(!lastMissingText){return;}
  try{await navigator.clipboard.writeText(lastMissingText);}
  catch(e){const ta=document.createElement('textarea');ta.value=lastMissingText;document.body.appendChild(ta);ta.select();try{document.execCommand('copy');}catch(_){}document.body.removeChild(ta);}
  const old=btn.textContent;btn.textContent='已复制';setTimeout(()=>{btn.textContent=old;},1500);log('待补全内容已复制到剪贴板');
}
function collectParams(){
  const o={};
  for(const k of ['unit_kw','project_code','date','dept','use_dept','manager','user','location'])o[k]=document.getElementById(k).value.trim();
  return o;
}
function paramsStaleNow(){
  if(!lastJobs||!lastJobs.length||!generatedParams)return false;
  const cur=collectParams();
  return ['unit_kw','project_code','date','dept','use_dept','manager','user','location'].some(
    k=>(cur[k]||'')!==(generatedParams[k]||''));
}
function updateParamsStaleStatus(){
  const status=document.getElementById('params_status');if(!status)return;
  if(paramsStaleNow())status.textContent='参数已变更，旧信息卡可能已过期，请重新生成';
}
function scheduleParamSave(){
  clearTimeout(paramSaveTimer);
  paramSaveTimer=setTimeout(async()=>{
    const id=currentTaskId;if(!id)return;
    const status=document.getElementById('params_status');
    try{
      await postJSON('/api/tasks/params',{task_id:id,params:collectParams()});
      if(status){
        if(paramsStaleNow())status.textContent='参数已保存；参数已变更，旧信息卡可能已过期，请重新生成';
        else{status.textContent='参数已保存';setTimeout(()=>{if(status.textContent==='参数已保存')status.textContent='';},2000);}
      }
    }catch(e){if(status)status.textContent='参数保存失败：'+e.message;}
  },600);
}
function fillTemplateSelects(){
  const sel=document.getElementById('override_template');
  if(sel)sel.innerHTML='<option value="">按资产分类自动判断</option>'+
    (templateOptions||[]).filter(t=>t.available).map(t=>`<option value="${esc(t.id)}">${esc(t.display)}</option>`).join('');
  const up=document.getElementById('template_upload_id');
  if(up)up.innerHTML=(templateOptions||[]).map(t=>`<option value="${esc(t.id)}">${esc(t.display)}${t.available?'':'（需补充）'}</option>`).join('');
}
async function loadTemplateOptions(){
  if(templateOptions)return templateOptions;
  try{
    const r=await getJSON('/api/templates');
    templateOptions=r.templates||[];
    fillTemplateSelects();
  }catch(e){templateOptions=[];}
  return templateOptions;
}
async function loadTemplateManager(){
  const list=document.getElementById('template_manager_list');
  try{
    const r=await getJSON('/api/templates');
    templateOptions=r.templates||[];
    fillTemplateSelects();
    list.innerHTML='<table><tr><th>模板</th><th>状态</th><th>列/必填</th><th>路由</th><th>文件</th></tr>'+
      templateOptions.map(t=>`<tr><td>${esc(t.display)}</td>`+
        `<td>${t.available?'<span class="tag ok">可读取</span>':'<span class="tag err">缺失，需补充</span>'}</td>`+
        `<td>${t.columns||0} / ${t.required||0}</td><td>${esc(t.route||'')}</td><td>${esc(t.file||'')}</td></tr>`).join('')+'</table>';
  }catch(e){list.textContent='模板加载失败：'+e.message;}
}
async function uploadTemplate(){
  const id=document.getElementById('template_upload_id').value;
  const fi=document.getElementById('template_upload_file');
  const file=fi.files[0];
  const msg=document.getElementById('template_msg');
  if(!id){alert('请选择要替换的模板');return;}
  if(!file){alert('请选择 xlsx 模板文件');return;}
  msg.textContent='正在上传并校验模板…';
  busyShow('正在上传并校验模板…',file.name);
  try{
    const up=await uploadToolFile(file);
    const r=await postJSON('/api/templates/upload',{template_id:id,path:up.path});
    templateOptions=null;
    await loadTemplateManager();
    msg.textContent='已替换模板：'+(r.template&&r.template.display||id);
    fi.value='';
    log('已替换模板：'+(r.template&&r.template.display||id));
  }catch(e){msg.textContent='上传失败：'+e.message;}
  finally{busyHide();}
}
async function editItemOverride(key){
  const it=(previewItemRegistry||[]).find(x=>x.key===key);
  if(!it){alert('物品不存在，请重新解析');return;}
  if(!currentTaskId){alert('请先解析并保存当前对话');return;}
  currentOverrideKey=key;
  document.getElementById('override_item_name').textContent='物品：'+(it.name||'')+(it.spec?('（'+it.spec+'）'):'');
  document.getElementById('override_cls').value=it.cls||'';
  await loadTemplateOptions();
  const sel=document.getElementById('override_template');
  sel.value=it.template_id||'';
  if(sel.value!==(it.template_id||''))sel.value='';
  document.getElementById('override_msg').textContent='分类须为国标末级；模板留空则按资产分类自动判断。';
  document.getElementById('override_modal').style.display='flex';
}
function closeOverride(){document.getElementById('override_modal').style.display='none';}
async function saveItemOverride(){
  const cls=document.getElementById('override_cls').value.trim();
  const tid=document.getElementById('override_template').value;
  const msg=document.getElementById('override_msg');
  if(!currentTaskId||!currentOverrideKey)return;
  try{
    await postJSON('/api/tasks/item_override',{task_id:currentTaskId,key:currentOverrideKey,cls:cls,template_id:tid});
    closeOverride();
    await loadTask(currentTaskId);
    log('已保存物品人工修正');
  }catch(e){msg.textContent='保存失败：'+e.message;}
}
async function clearItemOverride(){
  const msg=document.getElementById('override_msg');
  if(!currentTaskId||!currentOverrideKey)return;
  try{
    await postJSON('/api/tasks/item_override',{task_id:currentTaskId,key:currentOverrideKey,cls:'',template_id:''});
    closeOverride();
    await loadTask(currentTaskId);
    log('已清除物品人工修正');
  }catch(e){msg.textContent='清除失败：'+e.message;}
}
function openAiReview(tid){
  const g=((lastCardPreview&&lastCardPreview.groups)||[]).find(x=>String(x.template_id||'')===String(tid||''));
  if(!g||!g.rows){alert('没有可复核的 AI 字段');return;}
  const colIndex={};(g.columns||[]).forEach((c,i)=>{colIndex[c]=i;});
  let html='';
  (g.rows||[]).forEach((row,ri)=>{
    const af=(g.row_ai_fields||[])[ri]||[];
    if(!af.length)return;
    const pv=(g.preview||[])[ri]||{};
    const key=(g.row_keys||[])[ri]||'';
    html+=`<div class="settings-group"><h4>${esc(pv.name||('第'+(ri+1)+'行'))}</h4>`;
    for(const field of af){
      const ci=colIndex[field];
      if(ci===undefined)continue;
      const val=row[ci]==null?'':row[ci];
      html+=`<label>${esc(field)} <input class="ai-review-input" data-key="${esc(key)}" data-field="${esc(field)}" value="${esc(val)}" style="width:100%"></label>`;
    }
    html+='</div>';
  });
  if(!html){alert('没有需要复核的 AI 字段');return;}
  document.getElementById('ai_review_body').innerHTML=html;
  document.getElementById('ai_review_msg').textContent='确认后这些字段将作为人工复核结果保存，不再显示为 AI 待复核。';
  document.getElementById('ai_review_modal').style.display='flex';
}
function closeAiReview(){document.getElementById('ai_review_modal').style.display='none';}
async function saveAiReview(){
  const msg=document.getElementById('ai_review_msg');
  if(!currentTaskId)return;
  const overrides={};
  for(const el of document.querySelectorAll('#ai_review_body .ai-review-input')){
    const k=el.dataset.key,f=el.dataset.field,v=el.value.trim();
    if(!k||!f)continue;
    if(!overrides[k])overrides[k]={};
    overrides[k][f]=v;
  }
  try{
    await postJSON('/api/tasks/field_override',{task_id:currentTaskId,overrides});
    closeAiReview();
    await loadTask(currentTaskId);
    await previewCard();
    log('已保存 AI 字段人工复核');
  }catch(e){msg.textContent='保存失败：'+e.message;}
}
function renderParse(r){
  const sel=document.getElementById('sheet');
  if(r.sheets&&r.sheets.length){sel.innerHTML='<option value="">（自动/第一个工作表）</option>'+r.sheets.map(s=>`<option>${esc(s)}</option>`).join('');sel.disabled=false;}
  else {sel.innerHTML='<option value="">（压缩包/文档无需选择工作表）</option>';sel.disabled=true;}
  if(r.task_sheet){sel.value=r.task_sheet;}
  const items=r.items||[];
  previewItemRegistry=items;
  const groups=r.groups||[];
  const feeRows=r.fee_rows||[];
  const bundleRows=r.bundles||[];
  const groupTags=groups.map(g=>`<span class="tag muted">${esc(g.template_name||'待判定模板')} ${g.item_count??0}</span>`).join('');
  document.getElementById('parse_info').innerHTML=
    `<span class="tag ok">源表识别 ${r.raw_count??0} 行</span><span class="tag ok">物品 ${items.length} 项（相同物品已合并数量）</span>`+
    groupTags+
    (feeRows.length?`<span class="tag warn">已平摊非资产费用 ${feeRows.length} 项</span>`:'')+
    (bundleRows.length?`<span class="tag warn">已自动合并设备+系统 ${bundleRows.length} 项</span>`:'')+
    `<span class="tag ${r.files&&r.files.length>=2?'ok':'muted'}">文件 ${r.files?r.files.length:0} 个</span>`+
    `<span class="tag ${(r.warnings||[]).length?'warn':'ok'}">警告 ${(r.warnings||[]).length}</span>`+info(r.project);
  document.getElementById('missing_info').innerHTML=missingBlock(r.missing,r.missing_text);
  let html=groups.length?groups.map(itemsGroupBlock).join(''):itemsTable(items);
  if(feeRows.length)html+=`<details><summary>非资产费用行（已平摊到资产原值，不单独生成卡）（${feeRows.length}）</summary><ul>${feeRows.map(x=>`<li>${esc(x.name||'')}：${x.amount==null?'金额缺失':esc(x.amount)+' 元'}（${x.allocated?'已平摊到 '+(x.recipient_count||0)+' 项资产':'未平摊'+(x.reason?'：'+esc(x.reason):'')}）</li>`).join('')}</ul></details>`;
  if(bundleRows.length)html+=`<details><summary>自动捆绑合并的设备+系统（请核对）（${bundleRows.length}）</summary><ul>${bundleRows.map(x=>`<li>${esc(x.hardware||'')} + ${esc(x.software||'')} → ${esc(x.merged_name||'')}</li>`).join('')}</ul></details>`;
  html+=filesBlock(r);
  if(r.warnings&&r.warnings.length)html+=`<details><summary>解析警告（${r.warnings.length}）</summary><ul>${r.warnings.slice(0,100).map(w=>`<li>${esc(w)}</li>`).join('')}</ul></details>`;
  if(r.files&&r.files.length)html+=`<details><summary>列映射 / 表头</summary><pre class="preview">${esc(JSON.stringify({mapping:r.mapping,header_row:r.header_row},null,1))}</pre></details>`;
  document.getElementById('preview_wrap').innerHTML=html;
  if(r.project){
    const map={mgmt_dept:'dept',dept:'use_dept',manager:'manager',user:'user',location:'location',date:'date'};
    for(const [pk,id] of Object.entries(map)){const el=document.getElementById(id);if(r.project[pk]&&!el.value)el.value=String(r.project[pk]).slice(0,10);}
  }
  return items;
}
async function parseFile(){
 const f=droppedFile || document.getElementById('file').files[0];
 if(!uploadedPath){
   try{
     if(uploadPromise){await uploadPromise;}
     else if(f){await ensureUpload(f);}
   }catch(e){log('上传失败：'+e.message);alert('上传失败：'+e.message);return;}
 }
 if(!uploadedPath){ alert('请先选择或拖入文件'); return; }
 const fd=new FormData();fd.append('path',uploadedPath);
 if(uploadedName)fd.append('filename',uploadedName);
 const sheet=document.getElementById('sheet').value;if(sheet)fd.append('sheet',sheet);
 for(const [k,v] of Object.entries(collectParams()))fd.append(k,v);
 if(currentTaskId)fd.append('task_id',currentTaskId);
 log('解析 '+(uploadedName||(f&&f.name)||'资料')+' …');
 // 清掉上一次的结果，避免压缩包/模型识别等耗时解析期间误看旧结果
 document.getElementById('parse_info').innerHTML='<span class="hint">解析中，请稍候…</span>';
 document.getElementById('missing_info').innerHTML='';
 document.getElementById('preview_wrap').innerHTML='';
 document.getElementById('card_preview').innerHTML='';
 busyShow('已上传 ✓　正在解析资料，请稍候…', uploadedName||'');
 try{
  const r=await post('/api/parse',fd);
  uploadPath=r.path;currentTaskId=r.task_id||null;lastJob=null;lastJobs=[];generatedParams=null;isBlankSession=false;syncDownloadBtn();
  setAiTaskLabel(r.task_name||uploadedName||'当前对话');
  const items=renderParse(r);
  log('  识别源表 '+(r.raw_count??0)+' 行 → 物品 '+items.length+' 项'+
      ((r.fee_rows||[]).length?'（已平摊非资产费用 '+r.fee_rows.length+' 项）':'')+
      '，缺失 '+((r.missing||[]).length)+' 项');
  refreshTasks();
 }catch(e){log('  解析失败：'+e.message);alert('解析失败：'+e.message);}
 finally{busyHide();}
}
async function queryUnits(){
 const kw=document.getElementById('unit_kw').value.trim();const d=document.getElementById('units');if(!kw){d.textContent='';document.getElementById('depts').textContent='';return;}
 const r=await (await fetch('/api/units?kw='+encodeURIComponent(kw))).json();
 d.innerHTML=r.units.map(([u,codes,n])=>`<div style="margin:4px 0"><b>${esc(u)}</b> <span class="hint">历史资产 ${n}</span><br>`+codes.map(([c,k])=>`<a href="#" onclick="document.getElementById('project_code').value='${esc(c)}';scheduleParamSave();return false" style="margin-right:10px;font-size:12px">${esc(c)} <span class="hint">×${esc(k)}</span></a>`).join('')+'</div>').join('')||'<span class="hint">总表中未找到该单位（新单位需客户提供项目代码）</span>';
 const dd=r.depts[0];document.getElementById('depts').innerHTML=dd?`<span class="hint">历史部门/管理人：<a href="#" onclick="document.getElementById('dept').value='${esc(dd.split(' / ')[0])}';document.getElementById('manager').value='${esc(dd.split(' / ')[1])}';scheduleParamSave();return false">${esc(dd)}</a>（仅供提示，以学校提供为准）</span>`:'';
}
function renderCardPreview(r){
  const box=document.getElementById('card_preview');
  const groups=r&&r.groups||[];
  if(groups.length){
    const maxShow=Math.max(50,Math.min(2000,Number(appSettings.previewRows)||200));
    let html='';
    for(const g of groups){
      const rowCount=g.row_count??((g.rows||[]).length);
      if(!g.available){
        html+=`<div class="tpl-group"><div class="row" style="margin-top:10px"><b>${esc(g.template_name||'待判定模板')}</b>`+
          `<span class="tag warn">${rowCount} 行</span><span class="tag err">模板不可用/未判定</span></div>`+
          `<div class="hint" style="color:#b3261e">${esc(g.error||'无法读取该模板')}</div></div>`;
        continue;
      }
      const rows=g.rows||[];
      if(!rows.length)continue;
      const shown=rows.slice(0,maxShow);
      const aiCount=Object.values(g.ai_fields||{}).reduce((a,x)=>a+(Array.isArray(x)?x.length:0),0);
      let h=`<div class="tpl-group"><div class="row" style="margin-top:10px"><span class="tag ok">${esc(g.template_name)} 信息卡预览（未生成文件）</span>`+
        `<span class="tag muted">共 ${rowCount} 行</span>`+
        (aiCount?`<span class="tag warn">AI提取需复核 ${aiCount}</span>`:'')+
        (rowCount>maxShow?`<span class="tag warn">仅显示前 ${maxShow} 行</span>`:'')+
        (aiCount?`<button class="small sec" type="button" onclick="openAiReview('${esc(g.template_id||'')}')">复核AI字段</button>`:'')+'</div>';
      h+=missingBlock(g.missing,g.missing_text);
      if(aiCount)h+='<div class="hint">浅蓝色单元格 = AI从资料提取的模板字段，需人工复核。</div>';
      h+='<div class="tblwrap"><table><tr>'+g.columns.map(c=>`<th>${esc(c)}</th>`).join('')+'</tr>';
      shown.forEach((row,ri)=>{
        const aiSet=new Set((g.row_ai_fields||[])[ri]||[]);
        h+='<tr>'+row.map((v,ci)=>{
          const empty=(v===null||v===undefined||v==='');
          const ai=aiSet.has(g.columns[ci]);
          const cls=(empty?'preview-empty ':'')+(ai?'preview-ai':'');
          const title=(ai?'AI提取，需人工复核：':'')+(v??'');
          return `<td class="${cls}" title="${esc(title)}">${empty?'':esc(v)}</td>`;
        }).join('')+'</tr>';
      });
      h+='</table></div></div>';
      html+=h;
    }
    box.innerHTML=html||'<div class="hint">没有可预览的行</div>';
    return;
  }
  if(!r||!r.rows||!r.rows.length){box.innerHTML='<div class="hint">没有可预览的行</div>';return;}
  const maxShow=Math.max(50,Math.min(2000,Number(appSettings.previewRows)||200));
  const shown=r.rows.slice(0,maxShow);
  let h=`<div class="row" style="margin-top:10px"><span class="tag ok">信息卡预览（未生成文件）</span>`+
    `<span class="tag muted">共 ${r.row_count} 行</span>`+
    (r.row_count>maxShow?`<span class="tag warn">仅显示前 ${maxShow} 行</span>`:'')+'</div>';
  h+=missingBlock(r.missing,r.missing_text);
  h+='<div class="tblwrap"><table><tr>'+r.columns.map(c=>`<th>${esc(c)}</th>`).join('')+'</tr>';
  for(const row of shown){
    h+='<tr>'+row.map(v=>{
      const empty=(v===null||v===undefined||v==='');
      return `<td class="${empty?'preview-empty':''}" title="${esc(v??'')}">${empty?'':esc(v)}</td>`;
    }).join('')+'</tr>';
  }
  h+='</table></div>';
  box.innerHTML=h;
}
async function previewCard(){
  if(!uploadPath){alert('请先上传并解析资料');return;}
  const fd=new FormData();fd.append('path',uploadPath);const s=document.getElementById('sheet').value;if(s)fd.append('sheet',s);
  for(const [k,v] of Object.entries(collectParams()))fd.append(k,v);
  if(currentTaskId)fd.append('task_id',currentTaskId);
  const btn=document.getElementById('preview_btn');btn.disabled=true;log('生成信息卡预览 …');
  try{
    const r=await post('/api/preview',fd);
    lastCardPreview=r;
    renderCardPreview(r);
    log('预览完成：'+(r.groups&&r.groups.length?'共 '+r.groups.length+' 个模板，':'共 ')+(r.row_count??r.total_items??0)+' 行（未生成文件）');
  }catch(e){log('预览失败：'+e.message);alert('预览失败：'+e.message);}
  finally{btn.disabled=false;}
}
function jobMissingDetails(j){
  if(!j.missing||!j.missing.length)return '';
  return `<details style="margin-top:6px"><summary>该模板待补全 ${j.missing.length} 项</summary><ul>${j.missing.map(m=>`<li>${esc(m)}</li>`).join('')}</ul></details>`;
}
function jobAiDetails(j){
  const entries=Object.entries(j.ai_fields||{});
  if(!entries.length)return '';
  const rows=entries.map(([k,v])=>{
    const names=Array.isArray(v)?v:[];
    const shown=names.slice(0,6).join('、')+(names.length>6?'…':'');
    return `<li>${esc(k)}（${names.length} 项：${esc(shown)}）</li>`;
  }).join('');
  return `<details style="margin-top:6px"><summary>AI提取字段（需人工复核）：${entries.length} 个字段</summary><ul>${rows}</ul></details>`;
}
function renderGenerated(jobs, missing, missingText){
  const box=document.getElementById('gen_result');
  if(!jobs||!jobs.length){box.innerHTML='';return;}
  const totalRows=jobs.reduce((a,j)=>a+(+j.rows||0),0);
  let h=`<div class="row"><span class="tag ok">已生成 ${jobs.length} 张信息卡</span><span class="tag muted">共 ${totalRows} 行</span>`+
    (missing&&missing.length?`<span class="tag warn">待补全 ${missing.length} 项</span>`:'<span class="tag ok">无缺项</span>')+
    (jobs.length>1?'<span class="hint">每张卡可单独下载，不做打包</span>':'')+'</div>';
  h+=missingBlock(missing,missingText);
  for(const j of jobs){
    const val=Object.values(j.validation||{}).reduce((a,b)=>a+(b?b.length:0),0);
    const aiCount=Object.values(j.ai_fields||{}).reduce((a,x)=>a+(Array.isArray(x)?x.length:0),0);
    h+=`<div class="tpl-group"><div class="row" style="margin-top:8px"><span class="tag ok">${esc(j.template_name||'')}</span>`+
      `<span class="hint">写入 ${j.rows} 行</span>`+
      (j.missing&&j.missing.length?`<span class="tag warn">缺 ${j.missing.length}</span>`:'')+
      (aiCount?`<span class="tag warn">AI提取需复核 ${aiCount}</span>`:'')+
      (val?`<span class="tag err">校验问题 ${val}</span>`:'<span class="tag ok">校验通过</span>')+
      `<button class="small" onclick="downloadJobId('${esc(j.id)}')">下载此卡（另存为…）</button></div>`+
      `<div class="hint">文件：${esc(j.name)}　人工复核后交付</div>`+
      jobMissingDetails(j)+
      jobAiDetails(j)+
      (val?`<div style="margin-top:4px"><b>校验问题：</b><ul>${Object.entries(j.validation||{}).map(([k,v])=>`<li>${esc(k)}（${v.length}）：${esc(v.slice(0,5).join('；'))}</li>`).join('')}</ul></div>`:'')+
      '</div>';
  }
  box.innerHTML=h;
}
async function generate(){
 if(!uploadPath){alert('请先在①上传并解析');return;}
 const fd=new FormData();fd.append('path',uploadPath);const s=document.getElementById('sheet').value;if(s)fd.append('sheet',s);
 for(const [k,v] of Object.entries(collectParams()))fd.append(k,v);
 if(currentTaskId)fd.append('task_id',currentTaskId);
 const btn=document.getElementById('gen_btn');btn.disabled=true;log('生成中 …');
 try{const r=await post('/api/generate',fd);if(r.task_id){currentTaskId=r.task_id;}
  lastJobs=r.generated||(r.id?[r]:[]);lastJob=lastJobs[0]||null;generatedParams=collectParams();
  const pstat=document.getElementById('params_status');if(pstat)pstat.textContent='';
  renderGenerated(lastJobs,r.missing,r.missing_text);
  syncDownloadBtn();
  log('  生成 '+lastJobs.length+' 张卡（'+(lastJobs.map(j=>j.template_name||'').join('、'))+'），共 '+
      lastJobs.reduce((a,j)=>a+(+j.rows||0),0)+' 行，待补全 '+((r.missing||[]).length)+' 项');
  refreshTasks();
 }catch(e){log('  生成失败：'+e.message);alert('生成失败：'+e.message);}finally{btn.disabled=false;}
}
async function downloadJob(job){
 if(!job)return;
 const name=job.name||'设备及家具资产信息卡.xlsx';
 try{
  if(window.showSaveFilePicker){
   const h=await window.showSaveFilePicker({suggestedName:name,types:[{description:'Excel 信息卡',accept:{'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet':['.xlsx']}}]});
   log('已选择保存位置：'+h.name+' …');
   const r=await fetch('/download/'+job.id);if(!r.ok)throw new Error('下载失败（'+r.status+'）');
   const w=await h.createWritable();await w.write(await r.blob());await w.close();
   log('已保存信息卡：'+h.name);
  }else{
   const r=await fetch('/download/'+job.id);if(!r.ok)throw new Error('下载失败（'+r.status+'）');
   const blob=await r.blob();const blobUrl=URL.createObjectURL(blob);
   const a=document.createElement('a');a.href=blobUrl;a.download=name;document.body.appendChild(a);a.click();a.remove();
   setTimeout(()=>URL.revokeObjectURL(blobUrl),5000);
   log('浏览器不支持保存位置选择，已走默认下载：'+name);
  }
 }catch(e){
  if(e&&e.name==='AbortError'){log('已取消保存');return;}
  log('保存失败：'+e.message);alert('保存失败：'+e.message);
 }
}
async function downloadLast(){ if(lastJob) return downloadJob(lastJob); }
function downloadJobId(id){
  const j=(lastJobs||[]).find(x=>x.id===id);
  if(j)downloadJob(j);
}
function syncDownloadBtn(){
  const b=document.getElementById('dl_btn');if(!b)return;
  if(!lastJobs||!lastJobs.length){
    b.disabled=true;b.className='sec';b.textContent='下载信息卡（另存为…）';
  }else if(lastJobs.length===1){
    b.disabled=false;b.className='';b.textContent='下载信息卡（另存为…）';
  }else{
    b.disabled=true;b.className='sec';b.textContent='多张卡：请在下方逐张下载';
  }
}
async function uploadToolFile(file){
  const fd=new FormData();fd.append('file',file);
  return await post('/api/upload',fd);
}
function setToolDropText(kind,value){
  const files=Array.isArray(value)?value:(value?[value]:[]);
  const text=document.getElementById(kind==='pdf'?'pdf2img_drop_text':'imgocr_drop_text');
  if(!text)return;
  if(!files.length){
    text.textContent=kind==='pdf'?'也可以把 PDF 拖到这里':'也可以把图片拖到这里';
  }else if(kind==='pdf'||files.length===1){
    text.textContent='已选择：'+files[0].name+'（'+fmtSize(files[0].size)+'）';
  }else{
    const names=files.slice(0,3).map(f=>f.name).join('、')+(files.length>3?' 等':'');
    text.textContent='已选择 '+files.length+' 张图片：'+names;
  }
}
function setToolFiles(kind,files){
  let arr=Array.from(files||[]).filter(Boolean);
  if(!arr.length)return;
  const input=document.getElementById(kind==='pdf'?'pdf2img_file':'imgocr_file');
  const exts=kind==='pdf'?['.pdf']:['.png','.jpg','.jpeg','.bmp','.webp','.tif','.tiff'];
  const valid=arr.filter(f=>exts.some(x=>(f.name||'').toLowerCase().endsWith(x)));
  if(!valid.length){
    alert(kind==='pdf'?'请拖入 PDF 文件':'请拖入图片文件（png/jpg/jpeg/bmp/webp/tif）');
    return;
  }
  if(kind==='pdf'){
    if(arr.length>1)alert('一次请拖入一个 PDF 文件');
    arr=[valid[0]];
  }else{
    if(valid.length<arr.length)alert('已忽略 '+(arr.length-valid.length)+' 个非图片文件');
    arr=valid;
  }
  toolFiles[kind]=kind==='pdf'?arr[0]:arr;
  setToolDropText(kind,toolFiles[kind]);
  try{const dt=new DataTransfer();arr.forEach(f=>dt.items.add(f));input.files=dt.files;}catch(e){}
  const msg=document.getElementById(kind==='pdf'?'pdf2img_msg':'imgocr_msg');if(msg)msg.textContent='';
  if(kind==='ocr'){const ta=document.getElementById('imgocr_text');if(ta)ta.value='';}
}
function setToolFile(kind,file){setToolFiles(kind,[file]);}
function bindToolDrop(kind){
  const drop=document.getElementById(kind==='pdf'?'pdf2img_drop':'imgocr_drop');
  const input=document.getElementById(kind==='pdf'?'pdf2img_file':'imgocr_file');
  if(!drop||!input)return;
  drop.addEventListener('click',e=>{if(e.target!==input)input.click();});
  input.addEventListener('change',()=>setToolFiles(kind,input.files||[]));
  ['dragenter','dragover'].forEach(ev=>drop.addEventListener(ev,e=>{
    e.preventDefault();e.stopPropagation();drop.classList.add('hover');
  }));
  ['dragleave','drop'].forEach(ev=>drop.addEventListener(ev,e=>{
    e.preventDefault();e.stopPropagation();drop.classList.remove('hover');
  }));
  drop.addEventListener('drop',e=>{
    const fs=e.dataTransfer&&e.dataTransfer.files;
    if(!fs||!fs.length)return;
    setToolFiles(kind,fs);
  });
}
async function pdfToImages(){
  const f=toolFiles.pdf||document.getElementById('pdf2img_file').files[0];
  const msg=document.getElementById('pdf2img_msg');
  if(!f){alert('请先选择 PDF 文件');return;}
  const pages=document.getElementById('pdf2img_pages').value.trim();
  const dpi=document.getElementById('pdf2img_dpi').value||'150';
  msg.textContent='正在上传并转换 PDF…';
  busyShow('正在把 PDF 转换为图片…',f.name);
  try{
    const up=await uploadToolFile(f);
    const fd=new FormData();fd.append('path',up.path);fd.append('name',up.name||f.name);
    fd.append('dpi',dpi);if(pages)fd.append('pages',pages);
    const r=await post('/api/tool/pdf-to-images',fd);
    msg.innerHTML=`已转换 ${r.count} 页（共 ${r.total_pages||r.count} 页）：<a href="${esc(r.download)}" download="${esc(r.name||'')}">下载图片压缩包（${esc(r.name||'')}）</a>`;
  }catch(e){msg.textContent='转换失败：'+e.message;}
  finally{busyHide();}
}
async function ocrPdf(){
  const f=toolFiles.pdf||document.getElementById('pdf2img_file').files[0];
  const msg=document.getElementById('pdf2img_msg');
  const ta=document.getElementById('imgocr_text');
  if(!f){alert('请先选择 PDF 文件');return;}
  const pages=document.getElementById('pdf2img_pages').value.trim();
  const dpi=document.getElementById('pdf2img_dpi').value||'150';
  msg.textContent='正在识别 PDF 文字…';
  busyShow('正在识别 PDF 文字…',f.name);
  try{
    const up=await uploadToolFile(f);
    const fd=new FormData();fd.append('path',up.path);
    fd.append('dpi',dpi);if(pages)fd.append('pages',pages);
    const r=await post('/api/tool/pdf-ocr',fd);
    ta.value=r.text||'';
    msg.textContent=ta.value?('识别完成：'+r.count+' 页，共 '+ta.value.length+' 字'):'未识别到文字';
    if(!ta.value)document.getElementById('imgocr_msg').textContent='未识别到文字';
  }catch(e){msg.textContent='识别失败：'+e.message;}
  finally{busyHide();}
}
async function ocrImage(){
  let files=Array.isArray(toolFiles.ocr)&&toolFiles.ocr.length?toolFiles.ocr:
    Array.from(document.getElementById('imgocr_file').files||[]);
  const msg=document.getElementById('imgocr_msg');
  const ta=document.getElementById('imgocr_text');
  if(!files.length){alert('请先选择图片文件');return;}
  msg.textContent='正在上传并识别图片文字…';
  busyShow('正在识别图片文字…',files.length===1?files[0].name:('共 '+files.length+' 张图片'));
  try{
    const parts=[];
    for(let i=0;i<files.length;i++){
      const f=files[i];
      msg.textContent='正在识别第 '+(i+1)+'/'+files.length+' 张图片…';
      try{
        const up=await uploadToolFile(f);
        const fd=new FormData();fd.append('path',up.path);
        const r=await post('/api/tool/image-ocr',fd);
        const t=(r.text||'').trim();
        parts.push(files.length>1?('【'+f.name+'】\\n'+t):t);
      }catch(e){parts.push('【'+(f.name||('第'+(i+1)+'张'))+'】识别失败：'+e.message);}
    }
    ta.value=parts.join('\\n\\n').trim();
    msg.textContent=ta.value?('识别完成，共 '+files.length+' 张，'+ta.value.length+' 字'):'未识别到文字';
  }catch(e){msg.textContent='识别失败：'+e.message;}
  finally{busyHide();}
}
async function copyOcrText(){
  const ta=document.getElementById('imgocr_text');
  const msg=document.getElementById('imgocr_msg');
  const text=(ta.value||'').trim();
  if(!text){msg.textContent='没有可复制的文字';return;}
  try{
    await navigator.clipboard.writeText(text);
    msg.textContent='已复制识别文字（'+text.length+' 字）';
  }catch(e){
    ta.focus();ta.select();
    try{document.execCommand('copy');msg.textContent='已复制识别文字（'+text.length+' 字）';}
    catch(_){msg.textContent='复制失败，请手动全选复制';}
  }
}
function downloadOcrText(){
  const ta=document.getElementById('imgocr_text');
  const text=(ta.value||'').trim();
  if(!text){alert('暂无识别文字');return;}
  const blob=new Blob([text],{type:'text/plain;charset=utf-8'});
  const url=URL.createObjectURL(blob);
  const a=document.createElement('a');a.href=url;a.download='识别文字.txt';
  document.body.appendChild(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),5000);
  log('已导出识别文字 TXT');
}
// ---------------- 工作台：任务列表 ----------------
function resetCenter(){
  uploadPath=null;currentTaskId=null;lastJob=null;lastJobs=[];generatedParams=null;lastMissingText='';droppedFile=null;
  lastCardPreview=null;previewItemRegistry=[];currentOverrideKey=null;
  uploadedPath=null;uploadedName=null;uploadedSize=0;uploadPromise=null;
  isBlankSession=false;
  const ps=document.getElementById('params_status');if(ps)ps.textContent='';
  const fi=document.getElementById('file');if(fi)fi.value='';
  for(const id of ['unit_kw','project_code','date','dept','use_dept','manager','user','location']){
    const el=document.getElementById(id);if(el)el.value='';
  }
  setUploadedUI(null);
  setAiTaskLabel('未选择');
  document.getElementById('fname').textContent='支持 zip / rar（xlsx 本地解析；pdf/图片由 DeepSeek 视觉模型统一识别，不使用 OCR）';
  document.getElementById('parse_info').innerHTML='';
  document.getElementById('missing_info').innerHTML='';
  document.getElementById('preview_wrap').innerHTML='';
  document.getElementById('gen_result').innerHTML='';
  document.getElementById('card_preview').innerHTML='';
  document.getElementById('units').textContent='输入单位名后，列出历史用过的项目代码（候选，默认 Top1）';
  document.getElementById('depts').textContent='';
  syncDownloadBtn();
  const sel=document.getElementById('sheet');
  if(sel){sel.innerHTML='<option value="">（自动选第一个工作表）</option>';sel.disabled=false;}
}
function renderChat(chat){
  const box=document.getElementById('ai_log');
  box.innerHTML='';
  if(!chat||!chat.length){
    box.innerHTML='<div class="hint">暂无聊天记录</div>';
    return;
  }
  for(const m of chat){
    if(m.role==='user')aiAppend('user',m.text||'');
    else if(m.role==='assistant')aiAppend('bot',m.text||'');
    else if(m.role==='error')aiAppend('err',m.text||'');
  }
}
async function newTask(){
  const blankLog=document.getElementById('ai_log');
  if(currentTaskId && !uploadPath && isBlankSession && !blankLog.querySelector('.ai-msg')){
    renderChat([]);
    return;
  }
  try{
    const r=await postJSON('/api/tasks/new',{});
    resetCenter();
    currentTaskId=r.id;isBlankSession=true;uploadPath=null;lastJob=null;lastJobs=[];generatedParams=null;
    renderTasks(r.tasks||[]);
    setAiTaskLabel((r.task&&r.task.name)||'新对话');
    document.getElementById('fname').textContent='新对话：把学校资料拖到上方，或点击选择文件';
    renderChat([]);
    log('已新开对话：'+((r.task&&r.task.name)||''));
  }catch(e){alert('新开对话失败：'+e.message);}
}
function renderTasks(tasks){
  if(Array.isArray(tasks)){
    allTasks=tasks;
  }
  hideTaskMenu();
  const ul=document.getElementById('task_list');
  if(!allTasks.length){
    ul.innerHTML='<li class="hint" style="background:none;cursor:default">暂无对话，拖入资料开始</li>';
    return;
  }
  const q=(document.getElementById('task_search').value||'').trim().toLowerCase();
  const sf=document.getElementById('task_status_filter').value||'';
  const list=allTasks.filter(t=>(!sf||t.status===sf) &&
    (!q||(String(t.name||'')+' '+(t.unit_kw||'')).toLowerCase().includes(q)));
  if(!list.length){
    ul.innerHTML='<li class="hint" style="background:none;cursor:default">没有匹配的对话</li>';
    return;
  }
  ul.innerHTML=list.map(t=>{
    const st=(t.status==='generated')?((t.generated_count||1)>1?'已生成 '+t.generated_count+' 张':'已生成'):(t.status==='parsed'?'已解析':(t.status==='new'?'待上传':''));
    const meta=[(t.created||'').replace('T',' ').slice(0,16),
      (t.status!=='new'?'物品 '+(t.item_count??'?')+(t.missing_count?' · 缺 '+t.missing_count:''):''),
      st].filter(Boolean).join(' · ');
    return `<li class="${t.id===currentTaskId?'active':''}" onclick="loadTask('${esc(t.id)}')" oncontextmenu="showTaskMenu(event,'${esc(t.id)}')">
      <span class="tname" title="${esc(t.name||'')}">${esc(t.name||'未命名')}</span>
      <span class="tmeta">${esc(meta)}</span>
      <span class="tacts">
        <button class="tedit" type="button" title="重命名对话" onclick="event.stopPropagation();renameTask('${esc(t.id)}')">✎</button>
      </span></li>`;
  }).join('');
}
async function renameTask(id){
  const t=(allTasks||[]).find(x=>x.id===id);
  const name=prompt('对话名称',t?(t.name||''):'');
  if(name===null)return;
  const nn=name.trim();
  if(!nn){alert('名称不能为空');return;}
  try{
    const r=await postJSON('/api/tasks/rename',{task_id:id,name:nn});
    if(id===currentTaskId)setAiTaskLabel(nn);
    renderTasks(r.tasks||[]);
  }catch(e){alert('重命名失败：'+e.message);}
}
async function deleteTask(id){
  if(appSettings.confirmDelete && !confirm('删除这个对话？该对话的上传资料、参数、聊天记录和已生成的信息卡都会删除，且不可恢复。'))return;
  try{
    const r=await postJSON('/api/tasks/delete',{task_id:id});
    if(id===currentTaskId){
      if(r.tasks&&r.tasks.length){
        renderTasks(r.tasks);await loadTask(r.tasks[0].id);
      }else{
        renderTasks([]);resetCenter();await newTask();
      }
    }else{
      renderTasks(r.tasks||[]);
    }
    log('已删除对话');
  }catch(e){alert('删除失败：'+e.message);}
}
function hideTaskMenu(){
  const m=document.getElementById('task_ctx_menu');
  if(m)m.style.display='none';
  taskMenuId=null;
}
function showTaskMenu(e,id){
  e.preventDefault();e.stopPropagation();
  const m=document.getElementById('task_ctx_menu');
  if(!m)return;
  taskMenuId=id;
  m.style.display='block';
  const w=m.offsetWidth||140,h=m.offsetHeight||38;
  m.style.left=Math.max(8,Math.min(e.clientX,window.innerWidth-w-8))+'px';
  m.style.top=Math.max(8,Math.min(e.clientY,window.innerHeight-h-8))+'px';
}
function contextDeleteTask(){
  const id=taskMenuId;
  hideTaskMenu();
  if(id)return deleteTask(id);
}
function onTaskFilterChange(){
  hideTaskMenu();
  renderTasks();
}
function exportTasks(){
  const a=document.createElement('a');
  a.href='/api/tasks/export';
  a.download='workbench_tasks_backup.json';
  document.body.appendChild(a);a.click();a.remove();
  log('已导出对话备份');
}
async function refreshTasks(){
  try{const r=await getJSON('/api/tasks');renderTasks(r.tasks||[]);}
  catch(e){/* 任务列表失败不打断主流程 */}
}
async function loadTask(id){
  try{
    const r=await getJSON('/api/tasks/'+encodeURIComponent(id));
    const ps=document.getElementById('params_status');if(ps)ps.textContent='';
    if(!r.path){
      resetCenter();
      currentTaskId=id;uploadPath=null;lastJob=null;lastJobs=[];generatedParams=null;isBlankSession=true;droppedFile=null;
      const bp=r.params||{};
      for(const k of ['unit_kw','project_code','date','dept','use_dept','manager','user','location']){
        if(k in bp){const el=document.getElementById(k);if(el)el.value=bp[k]||'';}
      }
      document.getElementById('fname').textContent='新对话：把学校资料拖到上方，或点击选择文件';
      setAiTaskLabel(r.task_name||'新对话');
      renderChat(r.chat||[]);
      refreshTasks();
      log('打开新对话');
      return;
    }
    currentTaskId=id;uploadPath=r.path;lastJobs=r.last_jobs||(r.last_job?[r.last_job]:[]);lastJob=lastJobs[0]||null;generatedParams=r.generated_params||null;droppedFile=null;isBlankSession=false;
    uploadedPath=r.path;uploadedName=r.task_name||String(r.path).split(/[\\/]/).pop();
    uploadedSize=0;uploadPromise=null;
    document.getElementById('file').value='';
    setUploadedUI(null);
    document.getElementById('fname').textContent='已上传：'+uploadedName+'（历史任务）';
    document.getElementById('fname').classList.add('uploaded');
    document.getElementById('dropzone').classList.add('uploaded');
    setAiTaskLabel(r.task_name||uploadedName);
    const params=r.params||{};
    for(const id of ['unit_kw','project_code','date','dept','use_dept','manager','user','location']){
      const el=document.getElementById(id);if(el)el.value='';
    }
    for(const k of ['unit_kw','project_code','date','dept','use_dept','manager','user','location']){
      if(k in params){const el=document.getElementById(k);if(el)el.value=params[k]||'';}
    }
    const proj=r.project||{};
    const fb={date:proj.date,dept:proj.mgmt_dept,manager:proj.manager,user:proj.user,location:proj.location};
    for(const [id,val] of Object.entries(fb)){
      const el=document.getElementById(id);if(el&&!el.value&&val)el.value=String(val).slice(0,10);
    }
    updateParamsStaleStatus();
    renderParse(r);
    renderGenerated(lastJobs,r.missing,r.missing_text);
    document.getElementById('card_preview').innerHTML='';
    syncDownloadBtn();
    renderChat(r.chat||[]);
    refreshTasks();
    log('加载任务：'+(r.task_sheet||'')+' / '+(r.path||''));
  }catch(e){log('加载任务失败：'+e.message);alert('加载任务失败：'+e.message);}
}
// ---------------- 工作台：模型设置 ----------------
function renderModelStatus(){
  const p=modelCfg&&currentProfileId?modelCfg.profiles.find(x=>x.id===currentProfileId):null;
  const st=document.getElementById('model_status');
  if(!p){st.textContent='未配置模型';return;}
  const parts=[`当前模型：${p.name} / ${p.model||'未填写模型名'}`, p.is_local?'本机服务':'云端服务', p.has_key?'Key 已保存':'未保存 Key'];
  st.textContent=parts.join(' · ');
}
async function loadModelConfig(selectId){
  try{
    modelCfg=await getJSON('/api/models');
    const sel=document.getElementById('model_profile');
    const profiles=modelCfg.profiles||[];
    if(!profiles.length){sel.innerHTML='';currentProfileId=null;renderModelStatus();return;}
    let id=selectId||currentProfileId||modelCfg.active;
    if(!profiles.some(p=>p.id===id))id=profiles[0].id;
    sel.innerHTML=profiles.map(p=>`<option value="${esc(p.id)}">${esc(p.name)}</option>`).join('');
    sel.value=id;currentProfileId=id;
    pickProfile();
  }catch(e){
    document.getElementById('model_status').textContent='模型设置读取失败：'+e.message;
  }
}
function pickProfile(){
  if(!modelCfg)return;
  const id=document.getElementById('model_profile').value;
  const p=modelCfg.profiles.find(x=>x.id===id);
  if(!p)return;
  currentProfileId=p.id;
  document.getElementById('model_url').value=p.base_url||'';
  document.getElementById('model_name').value=p.model||'';
  const key=document.getElementById('model_key');
  key.value='';key.placeholder=p.has_key?'已保存；留空表示不修改':'填写 API Key';
  document.getElementById('model_cloud').checked=!!p.allow_cloud;
  document.getElementById('model_msg').textContent='';
  renderModelStatus();
}
async function saveModel(silent){
  try{
    const p=modelCfg&&currentProfileId?modelCfg.profiles.find(x=>x.id===currentProfileId):null;
    if(!p)throw new Error('请先新增模型方案');
    const payload={id:currentProfileId,name:p.name,
      base_url:document.getElementById('model_url').value.trim(),
      model:document.getElementById('model_name').value.trim(),
      allow_cloud:document.getElementById('model_cloud').checked};
    const key=document.getElementById('model_key').value.trim();
    if(key)payload.api_key=key;
    modelCfg=await postJSON('/api/models/save',payload);
    await loadModelConfig(currentProfileId);
    if(!silent)document.getElementById('model_msg').textContent='已保存，当前模型已设为：'+p.name;
    return true;
  }catch(e){
    document.getElementById('model_msg').textContent='保存失败：'+e.message;
    if(!silent)alert('保存模型设置失败：'+e.message);
    return false;
  }
}
async function addModel(){
  const name=prompt('新模型方案名称（如 DeepSeek、通义千问、本地 Ollama）');
  if(!name)return;
  try{
    const cfg=await postJSON('/api/models/add',{name});
    await loadModelConfig(cfg.new_id);
    document.getElementById('model_msg').textContent='已新增，请填写 Base URL / 模型名 / API Key 后保存';
  }catch(e){alert('新增模型失败：'+e.message);}
}
async function testModel(){
  const ok=await saveModel(true);
  if(!ok)return;
  const msg=document.getElementById('model_msg');msg.textContent='测试中…';
  try{
    const r=await postJSON('/api/models/test',{id:currentProfileId});
    msg.textContent='连接成功：'+(r.reply||'模型有返回');
  }catch(e){msg.textContent='连接失败：'+e.message;}
}
// ---------------- 工作台：AI 助手 ----------------
const AI_FIELD_LABELS={project_code:'项目代码',date:'取得/验收日期',dept:'管理部门',use_dept:'使用部门',manager:'管理人',user:'使用人',location:'存放地点',unit_kw:'单位关键字'};
function setAiTaskLabel(name){
  document.getElementById('ai_task_label').textContent='当前对话：'+(name||'未选择');
}
function applyAiParams(params){
  if(!params)return [];
  const changed=[];
  for(const [k,v] of Object.entries(params)){
    if(!(k in AI_FIELD_LABELS)||v===null||v===undefined||String(v).trim()==='')continue;
    const el=document.getElementById(k);if(!el)continue;
    el.value=String(v);
    changed.push(AI_FIELD_LABELS[k]+'='+v);
  }
  if(changed.length){
    if(params.unit_kw){try{queryUnits();}catch(e){}}
    scheduleParamSave();
    const box=document.getElementById('card_preview');if(box)box.innerHTML='';
    const txt='AI 已根据你的消息填入：'+changed.join('，')+'（可手动修改；核对后请重新预览/生成）';
    aiAppend('note',txt);log(txt);
  }
  return changed;
}
async function clearAi(){
  if(!currentTaskId){renderChat([]);return;}
  try{
    await postJSON('/api/ai/clear',{task_id:currentTaskId});
    renderChat([]);
    document.getElementById('ai_status').textContent='';
    log('已清空本对话的 AI 聊天记录（其他对话不受影响）');
  }catch(e){log('清空聊天失败：'+e.message);alert('清空聊天失败：'+e.message);}
}
function aiAppend(role,text){
  const box=document.getElementById('ai_log');
  const ph=box.querySelector('.hint');if(ph)ph.remove();
  const d=document.createElement('div');
  d.className='ai-msg '+(role==='user'?'ai-user':(role==='err'?'ai-err':(role==='note'?'ai-note':'ai-bot')));
  d.textContent=(role==='user'?'我：':(role==='err'?'错误：':(role==='note'?'':'AI：')))+text;
  box.appendChild(d);box.scrollTop=box.scrollHeight;
}
async function sendAi(promptText){
  let msg=promptText;
  if(!msg){msg=document.getElementById('ai_input').value.trim();}
  if(!msg){alert('请输入要问模型的内容');return;}
  if(!(await saveModel(true)))return;
  if(!currentTaskId){await newTask();if(!currentTaskId)return;}
  if(!promptText)document.getElementById('ai_input').value='';
  aiAppend('user',msg);
  const st=document.getElementById('ai_status');st.textContent='模型思考中…';
  try{
    const r=await postJSON('/api/ai/chat',{message:msg,task_id:currentTaskId,
      include_context:document.getElementById('ai_ctx').checked});
    aiAppend('bot',r.reply||'（模型没有返回内容）');
    if(r.params&&Object.keys(r.params).length){applyAiParams(r.params);}
    st.textContent=(r.profile?r.profile+'/'+r.model:'完成');
  }catch(e){
    aiAppend('err',e.message);st.textContent='调用失败';
  }
}
function aiQuick(kind){
  if(kind==='analyze')sendAi('请分析当前任务：资料识别是否正常、缺什么信息、有哪些风险点，并给出下一步建议。');
  else if(kind==='missing')sendAi('请根据当前任务，用简洁礼貌的中文起草一段发给学校的资料补充说明，列出需要补充的信息，便于我直接复制发送。');
}
function focusAiParams(){
  const el=document.getElementById('ai_input');
  const tpl='请提取以下项目参数：\\n项目代码：\\n日期（YYYY-MM-DD）：\\n管理部门：\\n使用部门：\\n管理人：\\n使用人：公用\\n存放地点：\\n单位：';
  if(!el.value.trim()||confirm('聊天输入框已有内容，是否替换为参数模板？'))el.value=tpl;
  el.focus();el.scrollIntoView({block:'center'});
  log('请在右侧聊天框补充参数后点击发送');
}
const drop=document.getElementById('dropzone'),fileInput=document.getElementById('file');
drop.addEventListener('click',()=>fileInput.click());
fileInput.addEventListener('change',onFilePicked);
['dragenter','dragover'].forEach(ev=>drop.addEventListener(ev,e=>{e.preventDefault();e.stopPropagation();drop.classList.add('hover');}));
['dragleave','drop'].forEach(ev=>drop.addEventListener(ev,e=>{e.preventDefault();e.stopPropagation();drop.classList.remove('hover');}));
drop.addEventListener('drop',e=>{
 const files=e.dataTransfer&&e.dataTransfer.files;
 if(!files||!files.length)return;
 if(files.length>1){alert('一次请拖入一个压缩包或一份清单（多个文件请先打包成 zip）');}
 setFile(files[0]);parseFile();
});
bindToolDrop('pdf');bindToolDrop('ocr');
for(const id of ['unit_kw','project_code','date','dept','use_dept','manager','user','location']){
  const el=document.getElementById(id);
  if(el){el.addEventListener('input',scheduleParamSave);el.addEventListener('change',scheduleParamSave);}
}
for(const [id,fn] of [['settings_modal',closeSettings],['override_modal',closeOverride],['ai_review_modal',closeAiReview]]){
  const m=document.getElementById(id);
  if(m)m.addEventListener('click',e=>{if(e.target===e.currentTarget)fn();});
}
document.addEventListener('keydown',e=>{
  if(e.key==='Escape'){closeSettings();closeOverride();closeAiReview();hideTaskMenu();}
});
document.addEventListener('click',()=>hideTaskMenu());
window.addEventListener('scroll',hideTaskMenu,true);
window.addEventListener('resize',hideTaskMenu);
applySettings();
async function initWorkbench(){
  await loadAppSettings();
  await refreshTasks();
  if(!document.querySelector('#task_list li[onclick]')){await newTask();}
  await loadModelConfig();
}
initWorkbench();
</script></body></html>"""


class Handler(BaseHTTPRequestHandler):
    def _json(self, obj, status=200):
        data = json.dumps(obj, ensure_ascii=False, default=str).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _html(self, text, status=200):
        data = text.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _file(self, path, name):
        with open(path, "rb") as f:
            data = f.read()
        from urllib.parse import quote
        self.send_response(200)
        self.send_header("Content-Type", "application/octet-stream")
        self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(name)}")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _bytes(self, data, name, mime="application/octet-stream"):
        from urllib.parse import quote
        self.send_response(200)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(name)}")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _form(self):
        n = int(self.headers.get("Content-Length", "0"))
        body = self.rfile.read(n)
        ctype = self.headers.get("Content-Type", "")
        if "multipart/form-data" in ctype:
            boundary = ctype.split("boundary=")[1].split(";")[0].strip()
            parts = _parse_multipart(body, boundary)
            return {k: (fn, data) for k, (fn, data) in parts.items()}
        return {k: (None, v[0].encode()) for k, v in parse_qs(body.decode("utf-8", "replace")).items()}

    def _val(self, form, k, default=""):
        if k in form:
            return form[k][1].decode("utf-8", "replace").strip()
        return default

    def log_message(self, fmt, *args):
        sys.stderr.write("%s - %s\n" % (self.address_string(), fmt % args))

    def _handle_json(self, path, payload):
        if path == "/api/tasks/new":
            t = workbench.create_blank()
            return self._json({"id": t["id"], "task": workbench.summary(t),
                               "tasks": workbench.list_tasks()})
        if path == "/api/settings":
            cur = _load_app_settings() or dict(DEFAULT_APP_SETTINGS)
            incoming = (payload or {}).get("settings")
            if isinstance(incoming, dict):
                cur.update(incoming)
            clean = _sanitize_app_settings(cur)
            _save_app_settings(clean)
            return self._json({"ok": True, "settings": clean})
        if path == "/api/tasks/delete":
            task_id = (payload or {}).get("task_id")
            task = workbench.delete_task(task_id) if task_id else None
            if not task:
                return self._json({"error": "对话不存在"}, 404)
            _cleanup_task_files(task)
            return self._json({"ok": True, "task_id": task_id, "tasks": workbench.list_tasks()})
        if path == "/api/tasks/delete_many":
            ids = (payload or {}).get("task_ids") or []
            removed = workbench.delete_tasks(ids)
            for t in removed:
                _cleanup_task_files(t)
            return self._json({"ok": True, "removed": len(removed), "tasks": workbench.list_tasks()})
        if path == "/api/tasks/rename":
            task_id = (payload or {}).get("task_id")
            name = str((payload or {}).get("name") or "").strip()
            if not task_id or not name:
                return self._json({"error": "对话名称不能为空"}, 400)
            task = workbench.update_task(task_id, name=name[:120])
            if not task:
                return self._json({"error": "对话不存在"}, 404)
            return self._json({"ok": True, "task": workbench.summary(task),
                               "tasks": workbench.list_tasks()})
        if path == "/api/tasks/params":
            task_id = (payload or {}).get("task_id")
            task = workbench.get_task(task_id) if task_id else None
            if not task:
                return self._json({"error": "对话不存在"}, 404)
            incoming = (payload or {}).get("params") or {}
            merged = dict(task.get("params") or {})
            for k in PARAM_KEYS:
                if k in incoming:
                    merged[k] = str(incoming.get(k) or "").strip()
            task = workbench.update_task(task_id, params=merged)
            return self._json({"ok": True, "task": workbench.summary(task)})
        if path == "/api/tasks/item_override":
            task_id = (payload or {}).get("task_id")
            task = workbench.get_task(task_id) if task_id else None
            key = str((payload or {}).get("key") or "").strip()
            if not task or not key:
                return self._json({"error": "对话或物品标识不存在"}, 400)
            raw_cls = (payload or {}).get("cls")
            cls_val = _normalize_cls_override(raw_cls)
            if cls_val is None:
                return self._json({"error": "资产分类须为国标末级分类，格式：编码-名称（如 A05020199-其他厨卫用具）"}, 400)
            tid = str((payload or {}).get("template_id") or "").strip()
            if tid and tid not in template_registry.TEMPLATES:
                return self._json({"error": "模板不存在"}, 400)
            overrides = dict(task.get("item_overrides") or {})
            entry = dict(overrides.get(key) or {})
            if cls_val:
                entry["cls"] = cls_val
            else:
                entry.pop("cls", None)
            if tid:
                entry["template_id"] = tid
            else:
                entry.pop("template_id", None)
            if entry:
                overrides[key] = entry
            else:
                overrides.pop(key, None)
            task = workbench.update_task(task_id, item_overrides=overrides)
            return self._json({"ok": True, "task": workbench.summary(task)})
        if path == "/api/tasks/field_override":
            task_id = (payload or {}).get("task_id")
            task = workbench.get_task(task_id) if task_id else None
            incoming = (payload or {}).get("overrides") or {}
            if not task or not isinstance(incoming, dict):
                return self._json({"error": "对话或复核内容不存在"}, 400)
            merged = dict(task.get("field_overrides") or {})
            for key, vals in incoming.items():
                key = str(key or "").strip()
                if not key or not isinstance(vals, dict):
                    continue
                entry = dict(merged.get(key) or {})
                for field, value in vals.items():
                    field = str(field or "").strip()
                    if not field:
                        continue
                    if value in (None, ""):
                        entry[field] = ""
                    else:
                        entry[field] = str(value).strip()
                merged[key] = entry
            task = workbench.update_task(task_id, field_overrides=merged)
            return self._json({"ok": True, "task": workbench.summary(task)})
        if path == "/api/templates/upload":
            tid = str((payload or {}).get("template_id") or "").strip()
            src = os.path.abspath(str((payload or {}).get("path") or ""))
            out_root = os.path.abspath(config.OUT_DIR) + os.sep
            if not tid or tid not in template_registry.TEMPLATES:
                return self._json({"error": "请选择要替换的模板"}, 400)
            if not src.startswith(out_root) or not os.path.exists(src) or not src.lower().endswith(".xlsx"):
                return self._json({"error": "请先上传 xlsx 模板文件"}, 400)
            try:
                info = template_registry.install_template(tid, src)
            except Exception as e:
                return self._json({"error": f"模板校验失败：{e}"}, 400)
            _discard_upload_if_unused(src)
            return self._json({"ok": True, "template": info})
        if path == "/api/models/save":
            return self._json(llm.save_profile(payload or {}))
        if path == "/api/models/add":
            return self._json(llm.add_profile((payload or {}).get("name")))
        if path == "/api/models/activate":
            return self._json(llm.activate_profile((payload or {}).get("id")))
        if path == "/api/models/test":
            return self._json(llm.test_connection((payload or {}).get("id")))
        if path == "/api/ai/clear":
            task_id = (payload or {}).get("task_id")
            task = workbench.get_task(task_id) if task_id else None
            if not task:
                return self._json({"error": "当前对话不存在"}, 404)
            workbench.update_task(task["id"], chat=[])
            return self._json({"ok": True, "task_id": task["id"]})
        if path == "/api/ai/chat":
            message = str((payload or {}).get("message") or "").strip()
            if not message:
                return self._json({"error": "请输入要问模型的内容"}, 400)
            task_id = (payload or {}).get("task_id")
            include_context = bool((payload or {}).get("include_context", True))
            task = workbench.get_task(task_id) if task_id else None
            chat = list((task or {}).get("chat") or [])
            prior = [m for m in chat[-12:] if m.get("role") in ("user", "assistant") and m.get("text")]
            context = ""
            if include_context and task and task.get("upload_path") and os.path.exists(task["upload_path"]):
                try:
                    context = _task_context(task)
                except Exception as e:
                    context = f"（任务上下文读取失败：{e}）"
            messages = [{"role": "system", "content": AI_SYSTEM}]
            if context:
                messages.append({"role": "system", "content": "当前任务资料上下文：\n" + context})
            for m in prior:
                messages.append({"role": m["role"], "content": str(m.get("text") or "")[:2000]})
            messages.append({"role": "user", "content": message[:4000]})
            tm = datetime.datetime.now().strftime("%H:%M")
            chat.append({"role": "user", "text": message, "time": tm})
            try:
                r = llm.call_chat(messages)
            except Exception as e:
                chat.append({"role": "error", "text": str(e), "time": tm})
                if task:
                    workbench.update_task(task["id"], chat=chat[-100:])
                raise
            reply_text, params = _parse_ai_reply(r.get("reply") or "")
            chat.append({"role": "assistant", "text": reply_text, "time": tm,
                         "profile": r.get("profile"), "model": r.get("model")})
            if task:
                updates = {"chat": chat[-100:]}
                if params:
                    merged = dict(task.get("params") or {})
                    merged.update(params)
                    updates["params"] = merged
                task = workbench.update_task(task["id"], **updates)
            return self._json({**r, "reply": reply_text, "params": params})
        return self._json({"error": "not found"}, 404)

    def do_GET(self):
        url = urlparse(self.path)
        if url.path in ("/", "/index.html"):
            return self._html(PAGE)
        if url.path == "/api/units":
            kw = parse_qs(url.query).get("kw", [""])[0]
            return self._json({"units": unit_candidates(kw), "depts": dept_candidates(kw)})
        if url.path == "/api/knowledge":
            return self._json({"sections": len(section_class_map()), "names": len(name_class_map())})
        if url.path == "/api/templates":
            out = []
            for tid in template_registry.ordered_ids():
                meta = template_registry.template_meta(tid)
                try:
                    info = template_registry.template_info(tid)
                    available, err = True, ""
                except Exception as e:
                    info, available, err = None, False, f"{type(e).__name__}: {e}"
                out.append({
                    "id": tid, "display": meta["display"], "file": meta["file"],
                    "sheet": meta["sheet"], "order": meta["order"],
                    "available": available, "columns": len(info["columns"]) if info else 0,
                    "required": len(info["required"]) if info else 0, "error": err,
                    "route": template_registry.route_hint(tid),
                })
            return self._json({"templates": out})
        if url.path == "/files/classification.xlsx":
            fp = os.path.join(os.path.dirname(os.path.abspath(__file__)), "docs", "资产分类清单.xlsx")
            if os.path.exists(fp):
                return self._file(fp, "资产分类清单.xlsx")
            return self._json({"error": "not found"}, 404)
        if url.path == "/api/models":
            return self._json(llm.public_config())
        if url.path == "/api/settings":
            return self._json({"settings": _load_app_settings()})
        if url.path == "/api/tasks":
            return self._json({"tasks": workbench.list_tasks()})
        if url.path == "/api/tasks/export":
            payload = json.dumps(workbench._load(), ensure_ascii=False, indent=1).encode("utf-8")
            name = "workbench_tasks_backup_" + datetime.datetime.now().strftime("%Y%m%d_%H%M%S") + ".json"
            return self._bytes(payload, name, "application/json; charset=utf-8")
        if url.path.startswith("/api/tasks/"):
            task_id = url.path.split("/")[-1]
            task = workbench.get_task(task_id)
            if not task:
                return self._json({"error": "任务不存在"}, 404)
            upload_path = task.get("upload_path")
            if not upload_path:
                return self._json(_blank_task_payload(task))
            if not os.path.exists(upload_path):
                return self._json({"error": "该任务的上传文件已不存在"}, 404)
            try:
                parsed = parse_any(upload_path, sheet=task.get("sheet"))
                params = task.get("params") or {}
                prep = prepare_groups(parsed, project_code=params.get("project_code") or None,
                                      date=params.get("date") or None, dept=params.get("dept") or None, use_dept=params.get("use_dept") or None,
                                      manager=params.get("manager") or None, user=params.get("user") or None,
                                      location=params.get("location") or None,
                                      unit_name=params.get("unit_kw") or None,
                                      item_overrides=task.get("item_overrides") or {},
                                      field_overrides=task.get("field_overrides") or {})
                if (task.get("raw_count") != len(parsed["rows"])
                        or task.get("item_count") != prep["total_items"]
                        or task.get("missing_count") != len(prep["missing"])):
                    proj = {k: (v.isoformat() if hasattr(v, "isoformat") else v)
                            for k, v in (parsed.get("project") or {}).items()}
                    task = workbench.update_task(
                        task["id"], raw_count=len(parsed["rows"]),
                        item_count=prep["total_items"], missing_count=len(prep["missing"]),
                        missing=prep["missing"], project=proj) or task
                return self._json(_serialize_parsed(parsed, prep, upload_path, params, task,
                                                     display_name=task.get("name")))
            except Exception as e:
                return self._json({"error": f"任务加载失败：{type(e).__name__}: {e}"}, 500)
        if url.path.startswith("/download/"):
            job_id = url.path.split("/")[-1]
            job = JOBS.get(job_id)
            if job and os.path.exists(job["out_path"]):
                return self._file(job["out_path"], job["name"])
            task = workbench.find_by_job(job_id)
            if task:
                for f in task.get("generated_files") or []:
                    if f.get("id") == job_id and os.path.exists(f.get("path") or ""):
                        return self._file(f["path"], f.get("name") or "信息卡.xlsx")
            if task and task.get("generated_path") and os.path.exists(task["generated_path"]):
                return self._file(task["generated_path"], task.get("generated_name") or "信息卡.xlsx")
            return self._json({"error": "not found"}, 404)
        return self._json({"error": "not found"}, 404)

    def do_POST(self):
        url = urlparse(self.path)
        try:
            ctype = (self.headers.get("Content-Type") or "").lower()
            if ctype.startswith("application/json"):
                n = int(self.headers.get("Content-Length", "0"))
                body = self.rfile.read(n)
                try:
                    payload = json.loads(body.decode("utf-8", "replace") or "{}")
                except json.JSONDecodeError:
                    return self._json({"error": "请求体不是合法 JSON"}, 400)
                return self._handle_json(url.path, payload)
            form = self._form()
            if url.path == "/api/upload":
                fn, data = form["file"]
                path = _save_upload(data, fn)
                meta = UPLOAD_FILES.get(path, {})
                return self._json({"path": path, "name": meta.get("name") or os.path.basename(fn or "输入"),
                                   "size": meta.get("size", len(data))})
            if url.path == "/api/parse":
                if "file" in form:
                    fn, data = form["file"]
                    path = _save_upload(data, fn)
                else:
                    path = os.path.abspath(self._val(form, "path"))
                    out_root = os.path.abspath(config.OUT_DIR) + os.sep
                    if not path.startswith(out_root) or not os.path.exists(path):
                        return self._json({"error": "上传文件不存在，请重新上传后再解析"}, 400)
                    fn = (self._val(form, "filename")
                          or (UPLOAD_FILES.get(path) or {}).get("name")
                          or os.path.basename(path))
                sheet = self._val(form, "sheet") or None
                params = {k: self._val(form, k) for k in PARAM_KEYS}
                unit_kw = params["unit_kw"]
                task = workbench.get_task(self._val(form, "task_id")) if self._val(form, "task_id") else None
                same_file = bool(task and task.get("upload_path") == path)
                item_ov = (task.get("item_overrides") or {}) if same_file else {}
                field_ov = (task.get("field_overrides") or {}) if same_file else {}
                parsed = parse_any(path, sheet=sheet)
                prep = prepare_groups(parsed, project_code=params["project_code"] or None,
                                      date=params["date"] or None, dept=params["dept"] or None, use_dept=params["use_dept"] or None,
                                      manager=params["manager"] or None, user=params["user"] or None,
                                      location=params["location"] or None, unit_name=unit_kw or None,
                                      item_overrides=item_ov, field_overrides=field_ov)
                proj = {k: (v.isoformat() if hasattr(v, "isoformat") else v)
                        for k, v in (parsed.get("project") or {}).items()}
                task_fields = {
                    "upload_path": path, "upload_name": os.path.splitext(os.path.basename(fn or "输入"))[0],
                    "sheet": sheet, "raw_count": len(parsed["rows"]),
                    "item_count": prep["total_items"], "missing_count": len(prep["missing"]),
                    "missing": prep["missing"], "params": {k: v for k, v in params.items() if v},
                    "project": proj, "status": "parsed",
                    "generated_id": None, "generated_name": None, "generated_path": None,
                    "generated_at": None, "generated_rows": None, "generated_files": [],
                    "item_overrides": item_ov, "field_overrides": field_ov,
                    "generated_params": None,
                }
                if task:
                    if not task.get("upload_path"):
                        task_fields["name"] = os.path.basename(fn or "输入")
                    task = workbench.update_task(task["id"], **task_fields)
                else:
                    task = workbench.create_task(name=os.path.basename(fn or "输入"), **task_fields)
                return self._json(_serialize_parsed(parsed, prep, path, params, task,
                                                     display_name=os.path.basename(fn or "")))
            if url.path == "/api/preview":
                path = self._val(form, "path")
                sheet = self._val(form, "sheet") or None
                params = {k: self._val(form, k) for k in PARAM_KEYS}
                task_id = self._val(form, "task_id")
                task = workbench.get_task(task_id) if task_id else None
                parsed = parse_any(path, sheet=sheet)
                if not parsed.get("rows"):
                    return self._json({"error": "未识别到可入库的物品，无法预览"}, 400)
                prep = prepare_groups(parsed, project_code=params["project_code"] or None,
                                      date=params["date"] or None, dept=params["dept"] or None, use_dept=params["use_dept"] or None,
                                      manager=params["manager"] or None, user=params["user"] or None,
                                      location=params["location"] or None,
                                      unit_name=params["unit_kw"] or None,
                                      item_overrides=(task or {}).get("item_overrides") or {},
                                      field_overrides=(task or {}).get("field_overrides") or {})
                groups_payload = []
                for grp in prep["groups"]:
                    columns = grp.get("columns") or []
                    rows_out = []
                    for row in grp.get("rows") or []:
                        vals = []
                        for col in columns:
                            v = row.get(col)
                            if isinstance(v, (datetime.datetime, datetime.date)):
                                v = v.strftime("%Y-%m-%d")
                            vals.append(v)
                        rows_out.append(vals)
                    groups_payload.append({
                        "template_id": grp.get("template_id"),
                        "template_name": grp.get("template_name"),
                        "template_path": grp.get("template_path"),
                        "template_sheet": grp.get("template_sheet"),
                        "available": grp.get("available"), "error": grp.get("error"),
                        "columns": columns, "required": grp.get("required") or [],
                        "rows": rows_out, "row_count": len(rows_out),
                        "item_count": grp.get("item_count"), "preview": grp.get("preview") or [],
                        "missing": grp.get("missing") or [],
                        "missing_text": grp.get("missing_text") or "",
                        "ai_fields": grp.get("ai_fields") or {},
                        "row_ai_fields": [(row.get("_ai_fields") or [])
                                          for row in (grp.get("rows") or [])],
                        "row_keys": [(row.get("_item_key") or "")
                                     for row in (grp.get("rows") or [])],
                    })
                out = {
                    "groups": groups_payload, "items": prep["items"],
                    "total_items": prep["total_items"],
                    "missing": prep["missing"], "missing_text": prep["missing_text"],
                    "fee_rows": prep.get("fee_rows", []),
                    "bundles": prep.get("bundles", []),
                    "params": {k: v for k, v in params.items() if v},
                }
                # 兼容旧接口（单模板/设备模板）
                dev = next((g for g in groups_payload if g.get("template_id") == "device"), None)
                dev = dev or (groups_payload[0] if groups_payload else None)
                if dev:
                    out.update({"columns": dev["columns"], "required": sorted(dev["required"]),
                                "rows": dev["rows"], "row_count": dev["row_count"]})
                return self._json(out)
            if url.path == "/api/generate":
                path = self._val(form, "path")
                sheet = self._val(form, "sheet") or None
                params = {k: self._val(form, k) for k in PARAM_KEYS}
                unit_kw = params["unit_kw"]
                task_id = self._val(form, "task_id")
                task = workbench.get_task(task_id) if task_id else None
                if task is None:
                    task = workbench.find_by_path(path)
                parsed = parse_any(path, sheet=sheet)
                if not parsed.get("rows"):
                    return self._json({"error": "未识别到可入库的物品，请检查上传资料（可在解析预览的“文件解析情况”查看原因）"}, 400)
                prep = prepare_groups(parsed, project_code=params["project_code"] or None,
                                      date=params["date"] or None, dept=params["dept"] or None, use_dept=params["use_dept"] or None,
                                      manager=params["manager"] or None, user=params["user"] or None,
                                      location=params["location"] or None,
                                      unit_name=unit_kw or None,
                                      item_overrides=(task or {}).get("item_overrides") or {},
                                      field_overrides=(task or {}).get("field_overrides") or {})
                usable = [g for g in prep["groups"]
                          if g.get("template_id") and g.get("available") and g.get("rows")]
                if not usable:
                    err = "没有可生成的信息卡：请检查资产分类是否已判定，或模板文件是否可读取"
                    bad = [g for g in prep["groups"] if g.get("error")]
                    if bad:
                        err += "（" + "；".join(f"{g.get('template_name')}: {g['error']}" for g in bad[:3]) + "）"
                    return self._json({"error": err}, 400)
                stem = (UPLOAD_NAMES.get(path)
                        or (task.get("upload_name") if task else None)
                        or os.path.splitext(os.path.basename(path))[0]
                        or "输入")
                stem = re.sub(r'[\\\\/:*?"<>|]', "_", str(stem)).strip() or "输入"
                generated, stored_files = [], []
                for g in usable:
                    name = f"{stem}_{g['template_name']}.xlsx"
                    job_id = uuid.uuid4().hex[:10]
                    final = os.path.join(config.OUT_DIR, f"{job_id}_{name}")
                    n = fill_card(final, g["rows"], template_path=g["template_path"],
                                  sheet_name=g["template_sheet"])
                    val = validate_card(final, g["template_sheet"], g["template_path"])
                    val_summary = {}
                    for _, kind, msg in val["issues"]:
                        val_summary.setdefault(kind, []).append(msg)
                    val_summary.pop("必填为空", None)
                    job = {"id": job_id, "name": name, "template_id": g["template_id"],
                           "template_name": g["template_name"], "rows": n,
                           "missing": g["missing"], "missing_text": g["missing_text"],
                           "validation": val_summary, "ai_fields": g.get("ai_fields") or {}}
                    JOBS[job_id] = {"out_path": final, "name": name,
                                    "template_id": g["template_id"]}
                    generated.append(job)
                    stored_files.append({**job, "path": final})
                res = {"generated": generated, "missing": prep["missing"],
                       "missing_text": prep["missing_text"]}
                if len(generated) == 1:
                    res.update(generated[0])
                if task:
                    task = workbench.update_task(
                        task["id"], status="generated",
                        generated_id=generated[0]["id"], generated_name=generated[0]["name"],
                        generated_path=stored_files[0]["path"],
                        generated_rows=generated[0]["rows"], generated_files=stored_files,
                        missing=prep["missing"], missing_count=len(prep["missing"]),
                        params={k: v for k, v in params.items() if v},
                        generated_params={k: v for k, v in params.items() if v})
                    res["task_id"] = task["id"]
                if prep["missing"]:
                    res["notify_text"] = notify.missing_text(
                        unit_kw, prep["missing"], sum(j["rows"] for j in generated),
                        "、".join(j["name"] for j in generated))
                    res["notify"] = notify.send_markdown(res["notify_text"])
                return self._json(res)
            if url.path == "/api/tool/pdf-to-images":
                path = os.path.abspath(self._val(form, "path"))
                out_root = os.path.abspath(config.OUT_DIR) + os.sep
                if not path.startswith(out_root) or not os.path.exists(path):
                    return self._json({"error": "请先选择并上传 PDF 文件"}, 400)
                if not path.lower().endswith(".pdf"):
                    return self._json({"error": "只能把 PDF 文件转换为图片"}, 400)
                try:
                    dpi = int(float(self._val(form, "dpi") or "150"))
                except ValueError:
                    dpi = 150
                dpi = max(72, min(300, dpi))
                pages = self._val(form, "pages") or None
                job_id = uuid.uuid4().hex[:10]
                raw_name = self._val(form, "name") or (UPLOAD_FILES.get(path) or {}).get("name") or os.path.basename(path)
                stem = os.path.splitext(os.path.basename(raw_name))[0] or "PDF"
                stem = re.sub(r'[\\/:*?"<>|]', "_", stem).strip() or "PDF"
                workdir = os.path.join(config.OUT_DIR, f"_tool_pdf_{job_id}")
                try:
                    conv = pdf_tools.pdf_to_images_zip(path, workdir, dpi=dpi, prefix=stem, pages=pages)
                    name = f"{stem}_PDF转图片.zip"
                    final = os.path.join(config.OUT_DIR, f"{job_id}_{name}")
                    os.replace(conv["zip_path"], final)
                    JOBS[job_id] = {"out_path": final, "name": name}
                    _discard_upload_if_unused(path)
                    return self._json({"ok": True, "id": job_id, "name": name,
                                       "count": conv["count"],
                                       "pages": conv.get("pages") or [],
                                       "total_pages": conv.get("total_pages"),
                                       "download": f"/download/{job_id}"})
                except Exception as e:
                    return self._json({"error": f"PDF 转图片失败：{type(e).__name__}: {e}"}, 400)
                finally:
                    shutil.rmtree(workdir, ignore_errors=True)
            if url.path == "/api/tool/pdf-ocr":
                path = os.path.abspath(self._val(form, "path"))
                out_root = os.path.abspath(config.OUT_DIR) + os.sep
                if not path.startswith(out_root) or not os.path.exists(path):
                    return self._json({"error": "请先选择并上传 PDF 文件"}, 400)
                if not path.lower().endswith(".pdf"):
                    return self._json({"error": "只能识别 PDF 文件"}, 400)
                try:
                    dpi = int(float(self._val(form, "dpi") or "150"))
                except ValueError:
                    dpi = 150
                dpi = max(72, min(250, dpi))
                pages = self._val(form, "pages") or None
                job_id = uuid.uuid4().hex[:10]
                workdir = os.path.join(config.OUT_DIR, f"_tool_pdfocr_{job_id}")
                try:
                    conv = pdf_tools.pdf_to_images_zip(path, workdir, dpi=dpi, prefix="PDF", pages=pages)
                    sections = []
                    for pno, img in zip(conv.get("pages") or [], conv.get("images") or []):
                        try:
                            t = llm.extract_text_from_image(img, hint=f"第{pno}页")
                        except Exception as e:
                            t = f"（第 {pno} 页识别失败：{e}）"
                        sections.append(f"【第 {pno} 页】\n{t}")
                    text = "\n\n".join(sections)
                    _discard_upload_if_unused(path)
                    return self._json({"ok": True, "text": text, "count": conv["count"],
                                       "pages": conv.get("pages") or []})
                except Exception as e:
                    return self._json({"error": f"PDF 文字识别失败：{type(e).__name__}: {e}"}, 400)
                finally:
                    shutil.rmtree(workdir, ignore_errors=True)
            if url.path == "/api/tool/image-ocr":
                path = os.path.abspath(self._val(form, "path"))
                out_root = os.path.abspath(config.OUT_DIR) + os.sep
                if not path.startswith(out_root) or not os.path.exists(path):
                    return self._json({"error": "请先选择并上传图片"}, 400)
                ext = os.path.splitext(path)[1].lower()
                if ext not in (".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff"):
                    return self._json({"error": "请选择图片文件（png/jpg/jpeg/bmp/webp/tif）"}, 400)
                name = self._val(form, "name") or (UPLOAD_FILES.get(path) or {}).get("name") or os.path.basename(path)
                try:
                    text = llm.extract_text_from_image(path, hint=name)
                except Exception as e:
                    return self._json({"error": f"图片文字识别失败：{e}"}, 400)
                _discard_upload_if_unused(path)
                return self._json({"ok": True, "text": text})
            return self._json({"error": "not found"}, 404)
        except Exception as e:
            import traceback
            traceback.print_exc()
            if isinstance(e, (ValueError, RuntimeError)):
                return self._json({"error": str(e)}, 400)
            return self._json({"error": f"{type(e).__name__}: {e}"}, 500)


def main():
    srv = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    print(f"入库信息卡回填系统已启动：http://127.0.0.1:{PORT}  （Ctrl+C 停止）")
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
