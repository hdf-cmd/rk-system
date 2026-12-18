# -*- coding: utf-8 -*-
"""模板元数据：列顺序、必填列（红色表头）、枚举、国标分类。"""
from openpyxl import load_workbook
from . import config

_CACHE = {}


def clear_cache():
    _CACHE.clear()


def card_template(template_path=None, sheet_name=None):
    """返回 {'columns': [...44 列...], 'required': [...], 'header_row': 1}。"""
    template_path = template_path or config.DEVICE_CARD_TEMPLATE
    sheet_name = sheet_name or config.DEVICE_CARD_SHEET
    key = (template_path, sheet_name)
    if key in _CACHE:
        return _CACHE[key]
    wb = load_workbook(template_path)
    ws = wb[sheet_name]
    columns, required = [], []
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(1, c)
        if cell.value in (None, ""):
            continue
        columns.append(str(cell.value).strip())
        fill = cell.fill.fgColor.rgb if (cell.fill and cell.fill.fill_type) else None
        if fill == "FFFF0000":
            required.append(str(cell.value).strip())
    info = {"columns": columns, "required": required, "header_row": 1}
    wb.close()
    _CACHE[key] = info
    return info


ENUM = {
    "政府会计科目": {"固定资产", "无形资产", "公共基础设施", "政府储备物资", "文物文化资产",
                   "保障性住房", "PPP项目资产", "在建工程", "长期股权投资", "长期债券投资",
                   "受托代理资产"},
    "资产状态": {"在用", "出租出借", "闲置", "待处置", "盘亏", "逾期在用"},
    "价值类型": {"历史成本", "重置成本", "现值", "公允价值", "名义金额"},
    "取得方式": {"新购", "调拨", "接受捐赠", "自建", "置换", "盘盈", "自行研制", "租赁", "其他"},
    "采购组织形式": {"集中采购机构采购", "部门集中采购", "分散采购"},
    "配置批准单位": {"发展改革部门", "财政部门", "机关事务主管部门", "主管部门", "本单位"},
    "是否共享共用": {"是", "否"},
    "折旧/摊销状态": {"提折旧", "已完成折旧", "不提折旧"},
}

_GB = None


def gb_codes():
    """国标分类 code -> (name, leaf, unit)。"""
    global _GB
    if _GB is None:
        wb = load_workbook(config.GB_CODE_FILE, read_only=True, data_only=True)
        d = {}
        for row in wb.worksheets[0].iter_rows(min_row=2, values_only=True):
            code, name, _, _, leaf, unit, _ = row
            if code and name:
                d[str(code).strip()] = (str(name).strip(), leaf, unit)
        wb.close()
        _GB = d
    return _GB
