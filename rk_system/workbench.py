# -*- coding: utf-8 -*-
"""工作台任务存储：本地 JSON（rk_system/out/workbench_tasks.json）。
任务字段：id/name/upload_path/params/raw_count/item_count/missing_count/status/生成产物等。
"""
import datetime
import json
import os
import threading
import uuid

from . import config

FILE = os.path.join(config.OUT_DIR, "workbench_tasks.json")
_LOCK = threading.Lock()
_MAX_TASKS = 200


def _now():
    return datetime.datetime.now().isoformat(timespec="seconds")


def _load():
    if not os.path.exists(FILE):
        return {"tasks": []}
    try:
        with open(FILE, encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict) and isinstance(data.get("tasks"), list):
            return data
    except Exception:
        pass
    return {"tasks": []}


def _save(data):
    tmp = FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    os.replace(tmp, FILE)


def summary(t):
    d = {k: t.get(k) for k in ("id", "name", "created", "updated", "status", "raw_count",
                               "item_count", "missing_count", "generated_name", "sheet")}
    files = t.get("generated_files") or []
    d["generated_count"] = len(files) or (1 if t.get("generated_id") else 0)
    d["generated_templates"] = [f.get("template_name") for f in files if f.get("template_name")]
    d["unit_kw"] = (t.get("params") or {}).get("unit_kw") or ""
    return d


def list_tasks():
    with _LOCK:
        data = _load()
    tasks = sorted(data["tasks"], key=lambda t: t.get("updated") or t.get("created") or "", reverse=True)
    return [summary(t) for t in tasks]


def get_task(task_id):
    with _LOCK:
        data = _load()
    for t in data["tasks"]:
        if t.get("id") == task_id:
            return dict(t)
    return None


def find_by_path(path):
    with _LOCK:
        data = _load()
    for t in data["tasks"]:
        if t.get("upload_path") == path:
            return dict(t)
    return None


def find_by_job(job_id):
    with _LOCK:
        data = _load()
    for t in data["tasks"]:
        if t.get("generated_id") == job_id or any(
                f.get("id") == job_id for f in (t.get("generated_files") or [])):
            return dict(t)
    return None


def create_task(**fields):
    t = {"id": uuid.uuid4().hex[:10], "created": _now(), "updated": _now(), "status": "parsed",
         "chat": []}
    t.update({k: v for k, v in fields.items() if v is not None})
    with _LOCK:
        data = _load()
        data["tasks"].insert(0, t)
        data["tasks"] = data["tasks"][:_MAX_TASKS]
        _save(data)
    return dict(t)


def create_blank(name=None):
    """新开对话：先建一个还没有上传文件的空白任务，等用户上传。"""
    name = name or ("新对话 " + datetime.datetime.now().strftime("%H:%M"))
    t = {"id": uuid.uuid4().hex[:10], "name": name, "created": _now(), "updated": _now(),
         "status": "new", "upload_path": None, "upload_name": None, "sheet": None,
         "raw_count": 0, "item_count": 0, "missing_count": 0, "missing": [],
         "params": {}, "project": {}, "chat": []}
    with _LOCK:
        data = _load()
        data["tasks"].insert(0, t)
        data["tasks"] = data["tasks"][:_MAX_TASKS]
        _save(data)
    return dict(t)


def update_task(task_id, **fields):
    with _LOCK:
        data = _load()
        target = None
        for t in data["tasks"]:
            if t.get("id") == task_id:
                target = t
                break
        if target is None:
            return None
        target.update(fields)
        target["updated"] = _now()
        _save(data)
        return dict(target)


def delete_task(task_id):
    with _LOCK:
        data = _load()
        target = next((t for t in data["tasks"] if t.get("id") == task_id), None)
        if target is None:
            return None
        data["tasks"] = [t for t in data["tasks"] if t.get("id") != task_id]
        _save(data)
        return dict(target)


def delete_tasks(task_ids):
    ids = {str(x) for x in (task_ids or [])}
    if not ids:
        return []
    with _LOCK:
        data = _load()
        removed = [t for t in data["tasks"] if t.get("id") in ids]
        if not removed:
            return []
        data["tasks"] = [t for t in data["tasks"] if t.get("id") not in ids]
        _save(data)
        return [dict(t) for t in removed]
