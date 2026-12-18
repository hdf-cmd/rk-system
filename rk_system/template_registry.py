# -*- coding: utf-8 -*-
"""多模板登记与资产分类 → 模板路由。"""
import os
import shutil

from . import config
from .templates import card_template, clear_cache

# order: 模板编号顺序；display: 界面/文件名使用；gov: 默认政府会计科目；depreciation: 默认折旧状态
TEMPLATES = {
    "land": {"order": 1, "file": "1_土地资产信息卡.xlsx", "sheet": "土地资产信息卡",
             "display": "土地资产信息卡", "gov": "固定资产", "depreciation": "提折旧"},
    "building": {"order": 2, "file": "2_房屋资产信息卡.xlsx", "sheet": "房屋资产信息卡",
                 "display": "房屋资产信息卡", "gov": "固定资产", "depreciation": "提折旧"},
    "vehicle": {"order": 3, "file": "3_车辆资产信息卡.xlsx", "sheet": "车辆资产信息卡",
                "display": "车辆资产信息卡", "gov": "固定资产", "depreciation": "提折旧"},
    "device": {"order": 4, "file": "4_设备及家具资产信息卡（经常）.xlsx", "sheet": "设备及家具资产信息卡",
               "display": "设备及家具资产信息卡", "gov": "固定资产", "depreciation": "提折旧"},
    "other_fixed": {"order": 5, "file": "5_其他固定资产信息卡（图书等）.xlsx", "sheet": "其他固定资产信息卡",
                    "display": "其他固定资产信息卡（图书等）", "gov": "固定资产", "depreciation": "不提折旧"},
    "intangible": {"order": 6, "file": "6_专利及信息数据等无形资产信息卡（经常）.xlsx",
                   "sheet": "专利及信息数据等无形资产信息卡",
                   "display": "专利及信息数据等无形资产信息卡", "gov": "无形资产", "depreciation": "提折旧"},
    "land_use": {"order": 61, "file": "6_1土地使用权资产信息卡.xlsx", "sheet": "土地资产信息卡",
                 "display": "土地使用权资产信息卡", "gov": "无形资产", "depreciation": "提折旧"},
    "infra_traffic": {"order": 7, "file": "7_交通公共基础设施资产信息卡.xlsx", "sheet": "交通公共基础设施资产信息卡",
                      "display": "交通公共基础设施资产信息卡", "gov": "公共基础设施", "depreciation": "提折旧"},
    "infra_water": {"order": 8, "file": "8_水利公共基础设施资产信息卡.xlsx", "sheet": "水利公共基础设施资产信息卡",
                    "display": "水利公共基础设施资产信息卡", "gov": "公共基础设施", "depreciation": "提折旧"},
    "infra_municipal": {"order": 9, "file": "9_市政公共基础设施资产信息卡.xlsx", "sheet": "市政公共基础设施资产信息卡",
                        "display": "市政公共基础设施资产信息卡", "gov": "公共基础设施", "depreciation": "提折旧"},
    "infra_other": {"order": 10, "file": "10_其他公共基础设施资产信息卡.xlsx", "sheet": "其他公共基础设施资产信息卡",
                    "display": "其他公共基础设施资产信息卡", "gov": "公共基础设施", "depreciation": "提折旧"},
    "gov_reserve": {"order": 11, "file": "11_政府储备物资资产信息卡.xlsx", "sheet": "政府储备物资资产信息卡",
                    "display": "政府储备物资资产信息卡", "gov": "政府储备物资", "depreciation": None},
    "culture": {"order": 12, "file": "12_文物文化资产信息卡.xlsx", "sheet": "文物文化资产信息卡",
                "display": "文物文化资产信息卡", "gov": "文物文化资产", "depreciation": "不提折旧"},
    "housing": {"order": 13, "file": "13_保障性住房资产信息卡.xlsx", "sheet": "保障性住房资产信息卡",
                "display": "保障性住房资产信息卡", "gov": "保障性住房", "depreciation": "提折旧"},
    "long_invest": {"order": 15, "file": "15_长期投资信息卡.xlsx", "sheet": "长期投资信息卡",
                    "display": "长期投资信息卡", "gov": "长期股权投资", "depreciation": None},
    "ppp": {"order": 16, "file": "16_PPP项目资产信息卡.xlsx", "sheet": "PPP项目资产信息卡",
            "display": "PPP项目资产信息卡", "gov": "PPP项目资产", "depreciation": "提折旧"},
    "entrusted": {"order": 17, "file": "17_受托代理资产信息卡.xlsx", "sheet": "受托代理资产信息卡",
                  "display": "受托代理资产信息卡", "gov": "受托代理资产", "depreciation": None},
}


def _path(tid):
    t = TEMPLATES[tid]
    fixed = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates_fixed", t["file"])
    if os.path.exists(fixed):
        return fixed
    return os.path.join(config.TEMPLATE_DIR, t["file"])


def template_meta(tid):
    t = TEMPLATES[tid]
    return {"id": tid, "order": t["order"], "display": t["display"],
            "path": _path(tid), "sheet": t["sheet"], "gov": t["gov"],
            "depreciation": t["depreciation"], "file": t["file"]}


def template_info(tid):
    """模板列/必填列（损坏模板会抛异常，由调用方处理）。"""
    t = TEMPLATES[tid]
    return card_template(_path(tid), t["sheet"])


def ordered_ids():
    return sorted(TEMPLATES, key=lambda x: TEMPLATES[x]["order"])


def route_by_class(cls):
    """按资产分类（代码-名称）返回应套用的模板 id；判断不了返回 None。"""
    if not cls:
        return None
    s = str(cls).strip()
    code = s.split("-", 1)[0].strip().upper()
    name = s.split("-", 1)[1] if "-" in s else ""
    if "保障性住房" in s:
        return "housing"
    if "公共基础设施" in s:
        if "交通" in s:
            return "infra_traffic"
        if "水利" in s:
            return "infra_water"
        if "市政" in s:
            return "infra_municipal"
        if "其他" in s:
            return "infra_other"
    if "政府储备物资" in s or code.startswith("B"):
        return "gov_reserve"
    if "PPP" in s.upper() or "PPP项目" in s:
        return "ppp"
    if code.startswith("A"):
        if code.startswith("A0203"):
            return "vehicle"
        if code.startswith("A01"):
            return "land" if code.startswith("A0103") else "building"
        if code.startswith("A03"):
            return "culture"
        if code.startswith("A04"):
            return "other_fixed"
        if code.startswith("A05"):
            return "device"
        if code.startswith("A06") or code.startswith("A07"):
            return "other_fixed"
        if code.startswith("A08"):
            return "land_use" if code.startswith("A08040101") else "intangible"
        if code.startswith("A09"):
            return "long_invest"
        if code.startswith("A10"):
            return "entrusted"
        if code.startswith("A02"):
            return "device"
    return None


ROUTE_HINTS = {
    "land": "A0103* 土地", "building": "A01* 房屋和构筑物（非 A0103）", "vehicle": "A0203* 车辆",
    "device": "A02* 其余设备 / A05* 家具和用具", "other_fixed": "A04/A06/A07 其他固定资产",
    "intangible": "A08* 无形资产（非 A08040101）", "land_use": "A08040101 土地使用权",
    "infra_traffic": "分类含“交通公共基础设施”", "infra_water": "分类含“水利公共基础设施”",
    "infra_municipal": "分类含“市政公共基础设施”", "infra_other": "分类含“其他公共基础设施”",
    "gov_reserve": "分类含“政府储备物资”或 B 开头", "culture": "A03* 文物和陈列品",
    "housing": "分类含“保障性住房”", "long_invest": "A09* 对外投资",
    "ppp": "分类含 PPP 项目", "entrusted": "A10* 受托代理资产",
}


def route_hint(tid):
    return ROUTE_HINTS.get(tid, "")


def install_template(tid, uploaded_path, sheet_name=None):
    """验证并安装上传的模板到 templates_fixed/，替换同 tid 的模板。"""
    if tid not in TEMPLATES:
        raise ValueError("模板不存在")
    t = TEMPLATES[tid]
    sheet = sheet_name or t["sheet"]
    info = card_template(uploaded_path, sheet)
    if not info.get("columns"):
        raise ValueError(f"上传文件中没有找到工作表「{sheet}」或表头")
    fixed_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates_fixed")
    os.makedirs(fixed_dir, exist_ok=True)
    target = os.path.join(fixed_dir, t["file"])
    shutil.copyfile(uploaded_path, target)
    clear_cache()
    new_info = template_info(tid)
    return {"id": tid, "display": t["display"], "file": t["file"],
            "columns": len(new_info["columns"]), "required": len(new_info["required"])}
