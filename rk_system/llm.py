# -*- coding: utf-8 -*-
"""模型接入：OpenAI 兼容 chat/completions（DeepSeek、通义、Ollama 等）。
配置保存在本机 rk_system/out/model_config.json，API Key 不回传到前端（只返回 has_key）。
云端模型必须显式勾选 allow_cloud 才会调用；本机地址（localhost/127.0.0.1）不需要。
"""
import base64
import io
import json
import os
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid

from . import config

FILE = os.path.join(config.OUT_DIR, "model_config.json")
_LOCK = threading.Lock()

DEFAULTS = {
    "active": "deepseek",
    "profiles": [
        {"id": "deepseek", "name": "DeepSeek", "base_url": "https://api.deepseek.com",
         "model": "deepseek-chat", "api_key": "", "allow_cloud": False, "parse_fallback": False},
        {"id": "ollama", "name": "本地/其他 OpenAI 兼容", "base_url": "http://127.0.0.1:11434/v1",
         "model": "qwen2.5:7b", "api_key": "", "allow_cloud": False, "parse_fallback": False},
        {"id": "qianfan-deepseek", "name": "百度千帆 DeepSeek（视觉）",
         "base_url": "https://qianfan.baidubce.com/v2", "model": "deepseek-v4.1-flash-1017",
         "api_key": "", "allow_cloud": False, "parse_fallback": False},
    ],
}


def _load():
    if not os.path.exists(FILE):
        return json.loads(json.dumps(DEFAULTS))
    try:
        with open(FILE, encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict) and isinstance(data.get("profiles"), list):
            return data
    except Exception:
        pass
    return json.loads(json.dumps(DEFAULTS))


def _save(data):
    tmp = FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    os.replace(tmp, FILE)


def _is_local(base_url):
    try:
        host = (urllib.parse.urlparse(base_url).hostname or "").lower()
    except Exception:
        return False
    return host in ("localhost", "127.0.0.1", "::1", "0.0.0.0")


def _public_profile(p):
    return {"id": p.get("id"), "name": p.get("name"), "base_url": p.get("base_url"),
            "model": p.get("model"), "has_key": bool(p.get("api_key")),
            "allow_cloud": bool(p.get("allow_cloud")), "is_local": _is_local(p.get("base_url", "")),
            "parse_fallback": bool(p.get("parse_fallback"))}


def public_config():
    data = _load()
    profiles = [_public_profile(p) for p in data.get("profiles", [])]
    return {"active": data.get("active"),
            "profiles": profiles,
            "active_profile": next((x for x in profiles if x["id"] == data.get("active")), None)}


def get_profile(profile_id=None):
    data = _load()
    pid = profile_id or data.get("active")
    for p in data.get("profiles", []):
        if p.get("id") == pid:
            return p
    return None


def save_profile(payload):
    pid = payload.get("id")
    with _LOCK:
        data = _load()
        target = next((p for p in data["profiles"] if p.get("id") == pid), None)
        if target is None:
            raise ValueError("模型方案不存在，请先新增模型")
        for k in ("name", "base_url", "model"):
            if k in payload and payload[k] is not None:
                target[k] = str(payload[k]).strip()
        if payload.get("api_key"):
            target["api_key"] = str(payload["api_key"]).strip()
        if "allow_cloud" in payload:
            target["allow_cloud"] = bool(payload["allow_cloud"])
        if "parse_fallback" in payload:
            target["parse_fallback"] = bool(payload["parse_fallback"])
        data["active"] = pid
        _save(data)
    return public_config()


def add_profile(name):
    name = (name or "").strip()
    if not name:
        raise ValueError("请填写模型名称")
    pid = uuid.uuid4().hex[:8]
    p = {"id": pid, "name": name[:40], "base_url": "", "model": "", "api_key": "",
         "allow_cloud": False, "parse_fallback": False}
    with _LOCK:
        data = _load()
        data["profiles"].append(p)
        data["active"] = pid
        _save(data)
    out = public_config()
    out["new_id"] = pid
    return out


def activate_profile(pid):
    with _LOCK:
        data = _load()
        if not any(p.get("id") == pid for p in data["profiles"]):
            raise ValueError("模型方案不存在")
        data["active"] = pid
        _save(data)
    return public_config()


def _endpoint(base_url):
    base = (base_url or "").strip().rstrip("/")
    if not base:
        raise ValueError("请先填写模型 Base URL")
    if base.endswith("/chat/completions"):
        return base
    return base + "/chat/completions"


def call_chat(messages, profile_id=None, max_tokens=None, temperature=0.2, timeout=90):
    profile = get_profile(profile_id)
    if profile is None:
        raise ValueError("未配置模型方案")
    base = (profile.get("base_url") or "").strip()
    model = (profile.get("model") or "").strip()
    if not base:
        raise ValueError("请先在模型设置填写 Base URL")
    if not model:
        raise ValueError("请先在模型设置填写模型名")
    local = _is_local(base)
    if not local:
        if not profile.get("allow_cloud"):
            raise ValueError("该模型不在本机，尚未允许把资料发送到云端。请在模型设置勾选“允许把文档内容发送到该模型（云端）”。")
        if not profile.get("api_key"):
            raise ValueError("云端模型需要 API Key，请先在模型设置填写并保存")
    url = _endpoint(base)
    body = {"model": model, "messages": messages, "temperature": temperature, "stream": False}
    if max_tokens:
        body["max_tokens"] = int(max_tokens)
    req = urllib.request.Request(
        url, data=json.dumps(body, ensure_ascii=False).encode("utf-8"),
        headers={"Content-Type": "application/json", "Accept": "application/json"})
    if profile.get("api_key"):
        req.add_header("Authorization", "Bearer " + profile["api_key"])
    raw = None
    for attempt in range(3):
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw = resp.read().decode("utf-8", "replace")
            break
        except urllib.error.HTTPError as e:
            detail = e.read().decode("utf-8", "replace")[:500]
            try:
                j = json.loads(detail)
                detail = (j.get("error") or {}).get("message") or detail
            except Exception:
                pass
            if e.code in (429, 500, 502, 503, 504) and attempt < 2:
                time.sleep(2 * (attempt + 1))
                continue
            raise RuntimeError(f"模型返回 HTTP {e.code}：{detail}")
        except urllib.error.URLError as e:
            if attempt < 2:
                time.sleep(2 * (attempt + 1))
                continue
            raise RuntimeError(f"无法连接模型服务：{e.reason}")
        except Exception as e:
            raise RuntimeError(f"模型调用失败：{type(e).__name__}: {e}")
    if raw is None:
        raise RuntimeError("模型调用失败：没有返回内容")
    try:
        data = json.loads(raw)
        content = data["choices"][0]["message"]["content"]
    except Exception:
        raise RuntimeError("模型返回格式不是 OpenAI chat/completions：" + raw[:200])
    return {"ok": True, "reply": content, "profile": profile.get("name"), "model": model,
            "usage": data.get("usage")}


def test_connection(profile_id=None):
    r = call_chat([{"role": "user", "content": "请只回复两个汉字：连接成功"}],
                  profile_id=profile_id, max_tokens=32, temperature=0, timeout=60)
    return {"ok": True, "reply": (r.get("reply") or "").strip()[:80],
            "profile": r.get("profile"), "model": r.get("model")}


def parse_fallback_enabled():
    """当前模型是否允许在规则解析失败时自动从 OCR 文本提取物品。"""
    p = get_profile()
    if not p or not p.get("parse_fallback"):
        return False
    base = (p.get("base_url") or "").strip()
    if not base or not (p.get("model") or "").strip():
        return False
    if _is_local(base):
        return True
    return bool(p.get("allow_cloud") and p.get("api_key"))


def extract_items_from_text(text, hint=""):
    """让当前模型从 OCR 文本中抽取物品行；返回与 parse_input 兼容的行字典列表。"""
    from .parse_input import SKIP_NAME_RE, _norm_name, _to_num
    text = (text or "").strip()
    if not text:
        return []
    system = (
        "你是扫描件/OCR 文本的结构化抽取器。请从下面的 OCR 文本里提取合同货物清单或采购清单中的物品，"
        "忽略表头、合计、法律条款、售后说明和重复的汇总表。只输出 JSON，格式："
        '{"items":[{"name":"物品名称","spec":"规格型号","brand":"品牌","unit":"单位",'
        '"qty":数量,"price":单价,"total":总价}]}。'
        "数字用数字类型（不要带逗号/货币符号）；无法确定的字段填 null；不要输出任何解释。"
    )
    user = (f"文件：{hint}\n" if hint else "") + "OCR 文本如下：\n" + text[:9000]
    r = call_chat([{"role": "system", "content": system},
                   {"role": "user", "content": user}],
                  max_tokens=2500, temperature=0, timeout=120)
    reply = r.get("reply") or ""
    raw = reply.strip().replace("```json", "").replace("```JSON", "").replace("```", "").strip()
    start = next((i for i, ch in enumerate(raw) if ch in "[{"), None)
    if start is None:
        raise RuntimeError("模型没有返回 JSON：" + reply[:200])
    try:
        obj, _ = json.JSONDecoder().raw_decode(raw[start:])
    except Exception as e:
        raise RuntimeError(f"模型返回的 JSON 无法解析：{e}")
    items = obj.get("items") if isinstance(obj, dict) else obj
    if not isinstance(items, list):
        raise RuntimeError("模型返回格式不是物品数组")

    def pick(d, *keys):
        for k in keys:
            if k in d and d[k] not in (None, ""):
                return d[k]
        return None

    out = []
    for it in items:
        if not isinstance(it, dict):
            continue
        name = _norm_name(str(pick(it, "name", "名称", "物品名称", "服务名称", "设备名称") or ""))
        if not name or SKIP_NAME_RE.match(name):
            continue
        spec = str(pick(it, "spec", "规格型号", "规格") or "").strip()
        brand = str(pick(it, "brand", "品牌") or "").strip()
        unit = str(pick(it, "unit", "单位") or "").strip()
        qty = _to_num(pick(it, "qty", "数量"))
        price = _to_num(pick(it, "price", "单价"))
        total = _to_num(pick(it, "total", "总价", "金额"))
        if qty is None and price and total:
            q = total / price
            if abs(q - round(q)) < 0.001:
                qty = int(round(q))
        if price is None and qty and total is not None:
            price = total / qty
        if total is None and price is not None and qty:
            total = price * qty
        out.append({"section": None, "name": name, "spec": spec, "brand": brand,
                    "unit": unit, "qty": qty, "price": price, "total": total,
                    "cls": "", "user": "", "dept": "", "manager": "", "mgmt_dept": "",
                    "location": "", "date": None, "note": ""})
    return out


EXTRACT_PROMPT = (
    "你是文档结构化抽取器。请从提供的合同货物清单/采购清单/送货单页面（文字或图片）中提取所有物品行，"
    "忽略表头、合计、法律条款、售后说明以及重复的汇总表；同一物品在清单中只应出现一次（同一物品多条时保留条目本身，"
    "不要擅自把数量相加或合并，数量、单价、总价以清单中该条为准）。"
    "只输出 JSON，格式：{\"items\":[{\"name\":\"物品名称\",\"spec\":\"规格型号\",\"brand\":\"品牌\","
    "\"unit\":\"单位\",\"qty\":数量,\"price\":单价,\"total\":总价}]}。"
    "数字用数字类型（不带逗号/货币符号）；名称/规格/单位尽量按原文填写；表头里同时有服务名称和设备名称时，"
    "name 用设备名称（若无则用服务名称），不要漏掉多行单元格里的完整名称；无法确定的字段填 null；不要输出任何解释。"
)


def _parse_items_reply(reply):
    """解析模型返回的 JSON，转成 parse_input 兼容的资产行。"""
    from .parse_input import SKIP_NAME_RE, _norm_name, _to_num
    raw = (reply or "").strip().replace("```json", "").replace("```JSON", "").replace("```", "").strip()
    start = next((i for i, ch in enumerate(raw) if ch in "[{"), None)
    if start is None:
        raise RuntimeError("模型没有返回 JSON：" + raw[:200])
    try:
        obj, _ = json.JSONDecoder().raw_decode(raw[start:])
    except Exception as e:
        raise RuntimeError(f"模型返回的 JSON 无法解析：{e}")
    items = obj.get("items") if isinstance(obj, dict) else obj
    if not isinstance(items, list):
        raise RuntimeError("模型返回格式不是物品数组")

    def pick(d, *keys):
        for k in keys:
            if k in d and d[k] not in (None, ""):
                return d[k]
        return None

    out = []
    for it in items:
        if not isinstance(it, dict):
            continue
        name = _norm_name(str(pick(it, "name", "名称", "物品名称", "服务名称", "设备名称") or ""))
        if not name or SKIP_NAME_RE.match(name):
            continue
        spec = str(pick(it, "spec", "规格型号", "规格") or "").strip()
        brand = str(pick(it, "brand", "品牌") or "").strip()
        unit = str(pick(it, "unit", "单位") or "").strip()
        qty = _to_num(pick(it, "qty", "数量"))
        price = _to_num(pick(it, "price", "单价"))
        total = _to_num(pick(it, "total", "总价", "金额"))
        if qty is None and price and total:
            q = total / price
            if abs(q - round(q)) < 0.001:
                qty = int(round(q))
        if price is None and qty and total is not None:
            price = total / qty
        if total is None and price is not None and qty:
            total = price * qty
        out.append({"section": None, "name": name, "spec": spec, "brand": brand,
                    "unit": unit, "qty": qty, "price": price, "total": total,
                    "cls": "", "user": "", "dept": "", "manager": "", "mgmt_dept": "",
                    "location": "", "date": None, "note": ""})
    return out


def image_data_url(path, max_side=1600, quality=82):
    """图片/PDF 页面图 → 缩放 JPEG → data:image/jpeg;base64,..."""
    from PIL import Image, ImageOps
    im = Image.open(path)
    try:
        im = ImageOps.exif_transpose(im)
    except Exception:
        pass
    if im.mode not in ("RGB", "L"):
        im = im.convert("RGB")
    if im.mode == "L":
        im = im.convert("RGB")
    im.thumbnail((max_side, max_side))
    buf = io.BytesIO()
    im.save(buf, format="JPEG", quality=quality)
    return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode("ascii")


def extract_items_multimodal(parts, hint=""):
    """用当前（视觉）模型识别一份文档；parts 为页面列表：
    [{"kind":"image","label":"第5页图片","path":...} 或 {"kind":"text","label":"第5页文字","text":...}]
    """
    parts = [p for p in (parts or []) if p]
    if not parts:
        return []
    content = [{"type": "text", "text": "请提取以下文件里的物品清单：" + (hint or "")}]
    text_budget = 12000
    for part in parts:
        label = part.get("label") or ""
        if part.get("kind") == "image" and part.get("path"):
            content.append({"type": "text", "text": f"--- {label} ---"})
            content.append({"type": "image_url",
                            "image_url": {"url": image_data_url(part["path"])}})
        elif part.get("kind") == "text" and part.get("text"):
            if text_budget <= 0:
                continue
            t = str(part["text"])[:text_budget]
            text_budget -= len(t)
            content.append({"type": "text", "text": f"--- {label} ---\n{t}"})
    r = call_chat([{"role": "system", "content": EXTRACT_PROMPT},
                   {"role": "user", "content": content}],
                  max_tokens=6000, temperature=0, timeout=240)
    return _parse_items_reply(r.get("reply") or "")


def extract_items_from_text(text, hint=""):
    """让当前模型从 OCR/文字内容中抽取物品行（保留给纯文本调用/验收用）。"""
    text = (text or "").strip()
    if not text:
        return []
    user = (f"文件：{hint}\n" if hint else "") + "OCR 文本如下：\n" + text[:9000]
    r = call_chat([{"role": "system", "content": EXTRACT_PROMPT},
                   {"role": "user", "content": user}],
                  max_tokens=4096, temperature=0, timeout=180)
    return _parse_items_reply(r.get("reply") or "")


def model_ready():
    """当前模型是否已配置并允许调用（用于自动判定/自动识别）。"""
    p = get_profile()
    if not p:
        return False
    base = (p.get("base_url") or "").strip()
    if not base or not (p.get("model") or "").strip():
        return False
    if _is_local(base):
        return True
    return bool(p.get("allow_cloud") and p.get("api_key"))


CLASSIFY_SYSTEM = (
    "你是固定资产分类判定助手。请严格依据《固定资产等资产基础分类与代码（国标2022版）》的末级分类候选，"
    "为每个物品选择最合适的资产分类编码。只能选择候选清单中的编码，且必须从候选里原样取编码；"
    "不确定时填 null，不要硬选。只输出 JSON："
    '{"items":[{"name":"物品名称","spec":"规格型号","code":"A05020199"}]}，不要解释。'
)


def classify_items(items, prefixes=None, hint=""):
    """让当前模型按国标末级分类候选给物品判定资产分类。
    返回 {物品名称: 分类编码}（只返回候选中的末级编码）。
    """
    from .templates import gb_codes
    gb = gb_codes()
    allow_prefixes = tuple(prefixes) if prefixes else tuple(f"A{i:02d}" for i in range(1, 11))
    candidates = []
    allowed = set()
    for code, (name, leaf, unit) in sorted(gb.items()):
        if leaf == "√" and code.startswith(allow_prefixes):
            candidates.append(f"{code}-{name}")
            allowed.add(code)
    if not candidates or not items:
        return {}
    lines = []
    for it in items:
        n, s, u = it.get("name", ""), it.get("spec", ""), it.get("unit", "")
        lines.append(f"- 名称：{n}；规格：{s or '未提供'}；单位：{u or '未提供'}")
    user = (
        ("文件：" + hint + "\n" if hint else "")
        + "候选末级分类（必须从以下选择，只返回编码）：\n" + "\n".join(candidates)
        + "\n\n待判断物品：\n" + "\n".join(lines)
        + '\n\n请返回 JSON：{"items":[{"name":"物品名称","spec":"规格型号","code":"编码"}]}。'
    )
    r = call_chat([{"role": "system", "content": CLASSIFY_SYSTEM},
                   {"role": "user", "content": user}],
                  max_tokens=4000, temperature=0, timeout=180)
    raw = (r.get("reply") or "").strip().replace("```json", "").replace("```JSON", "").replace("```", "").strip()
    start = next((i for i, ch in enumerate(raw) if ch in "[{"), None)
    if start is None:
        return {}
    try:
        obj, _ = json.JSONDecoder().raw_decode(raw[start:])
    except Exception:
        return {}
    out_items = obj.get("items") if isinstance(obj, dict) else obj
    if not isinstance(out_items, list):
        return {}
    out = {}
    for it in out_items:
        if not isinstance(it, dict):
            continue
        name = str(it.get("name") or "").strip()
        code = str(it.get("code") or "").strip()
        if not name or not code:
            continue
        code = code.split("-", 1)[0].strip()
        if code in allowed:
            out[name] = code
    return out


FIELD_EXTRACT_SYSTEM = (
    "你是资产入库资料字段提取助手。请只根据用户提供的物品资料（名称、规格、备注、来源列等）提取指定模板字段；"
    "资料中没有依据的字段必须填 null，禁止编造。只输出 JSON，不要解释："
    '{"items":[{"name":"物品名称","fields":{"字段名":"值"}}]}。'
)


def extract_template_fields(items, template_name, fields, hint=""):
    """从物品资料/源表未映射列中提取某模板的特有字段。
    返回 {物品名称: {字段名: 值}}，仅包含有值的字段。
    """
    if not items or not fields:
        return {}
    field_text = "、".join(fields)
    lines = []
    for it in items:
        parts = [f"名称={it.get('name', '')}",
                 f"规格={it.get('spec', '') or '未提供'}",
                 f"品牌={it.get('brand', '') or '未提供'}",
                 f"单位={it.get('unit', '') or '未提供'}",
                 f"数量={it.get('qty', '') if it.get('qty') is not None else '未提供'}",
                 f"备注={it.get('note', '') or '未提供'}"]
        project = it.get("project") or {}
        if project:
            parts.append("项目信息=" + "；".join(f"{k}={v}" for k, v in project.items() if v not in (None, "")))
        extras = it.get("extras") or {}
        if extras:
            parts.append("源表其他列=" + "；".join(f"{k}={v}" for k, v in extras.items() if v not in (None, "")))
        lines.append("- " + "；".join(parts))
    user = (
        (("文件：" + hint + "\n") if hint else "")
        + f"模板：{template_name}\n需要提取的字段：{field_text}\n"
        + "待处理物品：\n" + "\n".join(lines)
        + '\n\n只输出 JSON：{"items":[{"name":"物品名称","fields":{"字段名":"值"}}]}；无依据填 null。'
    )
    r = call_chat([{"role": "system", "content": FIELD_EXTRACT_SYSTEM},
                   {"role": "user", "content": user}],
                  max_tokens=3000, temperature=0, timeout=180)
    raw = (r.get("reply") or "").strip().replace("```json", "").replace("```JSON", "").replace("```", "").strip()
    start = next((i for i, ch in enumerate(raw) if ch in "[{"), None)
    if start is None:
        return {}
    try:
        obj, _ = json.JSONDecoder().raw_decode(raw[start:])
    except Exception:
        return {}
    out_items = obj.get("items") if isinstance(obj, dict) else obj
    if not isinstance(out_items, list):
        return {}
    fset = set(fields)
    out = {}
    for it in out_items:
        if not isinstance(it, dict):
            continue
        name = str(it.get("name") or "").strip()
        fields_out = it.get("fields")
        if not name or not isinstance(fields_out, dict):
            continue
        vals = {}
        for k, v in fields_out.items():
            k = str(k).strip()
            if k not in fset or v in (None, "", "null", "None", "无"):
                continue
            vals[k] = v
        if vals:
            out[name] = vals
    return out


OCR_IMAGE_SYSTEM = (
    "你是图片文字识别助手。请识别图片中的全部可见文字，尽量保持原有顺序、段落和换行；"
    "表格尽量按行输出。只输出识别到的文字，不要解释、不要总结、不要输出 Markdown 代码块；"
    "看不清或没有的内容不要编造。"
)


def extract_text_from_image(path, hint=""):
    """用当前视觉模型识别图片中的文字，返回纯文本。"""
    parts = [
        {"type": "text", "text": ("文件：" + hint + "\n" if hint else "") + "请识别这张图片里的全部文字。"},
        {"type": "image_url", "image_url": {"url": image_data_url(path, max_side=2000, quality=88)}},
    ]
    text = ""
    for _ in range(2):
        r = call_chat([{"role": "system", "content": OCR_IMAGE_SYSTEM},
                       {"role": "user", "content": parts}],
                      max_tokens=4096, temperature=0, timeout=240)
        text = (r.get("reply") or "").strip()
        if text:
            break
    if text.startswith("```"):
        lines = text.splitlines()
        if lines and lines[0].startswith("```"):
            lines = lines[1:]
        if lines and lines[-1].strip() == "```":
            lines = lines[:-1]
        text = "\n".join(lines).strip()
    return text
