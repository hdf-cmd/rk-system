# -*- coding: utf-8 -*-
"""路径与常量。"""
import os

HERE = os.path.dirname(os.path.abspath(__file__))


def _env_path(name, default):
    """环境变量覆盖路径；未设置时使用仓库内的默认位置（便于团队检出后直接运行）。"""
    value = os.environ.get(name)
    return os.path.abspath(os.path.expanduser(value)) if value else default


DATA_DIR = _env_path("RK_DATA_DIR", os.path.join(HERE, "data"))
OUT_DIR = _env_path("RK_OUT_DIR", os.path.join(HERE, "out"))

# 模板、国标分类字典的默认文件随仓库提供；部署时可用环境变量指向自己的目录/文件。
TEMPLATE_DIR = _env_path("RK_TEMPLATE_DIR", os.path.join(HERE, "templates"))
GB_CODE_FILE = _env_path(
    "RK_GB_CODE_FILE", os.path.join(DATA_DIR, "固定资产等资产基础分类与代码（国标2022版).xlsx"))
COMPLETED_ROOT = _env_path("RK_COMPLETED_ROOT", os.path.join(HERE, "samples"))

# 第一期试点模板：设备及家具资产信息卡（经常）
DEVICE_CARD_TEMPLATE = os.path.join(TEMPLATE_DIR, "4_设备及家具资产信息卡（经常）.xlsx")
DEVICE_CARD_SHEET = "设备及家具资产信息卡"

UNIT_PROJECT_CODES = _env_path("RK_UNIT_PROJECT_CODES", os.path.join(DATA_DIR, "unit_project_codes.json"))
UNIT_DEPARTMENTS = _env_path("RK_UNIT_DEPARTMENTS", os.path.join(DATA_DIR, "unit_departments.json"))
UNIT_ALIASES = _env_path("RK_UNIT_ALIASES", os.path.join(DATA_DIR, "unit_aliases.json"))

# 固定默认值（来自 4286 条历史记录的实际做法）
DEVICE_DEFAULTS = {
    "政府会计科目": "固定资产",
    "采购组织形式": "部门集中采购",
    "取得方式": "新购",
    "资产用途": "209000-其他",
    "配置批准单位": "本单位",
    "价值类型": "历史成本",
    "非财政拨款（元）": 0,
    "折旧/摊销状态": "提折旧",
    "资产状态": "在用",
    "使用责任主体": "单位",
    "是否共享共用": "否",
    "品牌": "无",
}

for _d in (DATA_DIR, OUT_DIR):
    os.makedirs(_d, exist_ok=True)

# 折旧/摊销年限（月）：历史 4269 行中仅 A05040499 填 60，其余留空由系统计算
LIFE_BY_CLASS_CODE = {"A05040499": 60}

# 数量规则（2026-12-17 晚）：不再按数量拆行；相同物品（名称/规格/单位/单价一致）合并数量与原值
