# -*- coding: utf-8 -*-
"""生成三份交付文档：模板登记表.xlsx、字段映射表.xlsx、资料清单模板.docx。"""
import io
import os
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..")))
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from rk_system.parse_input import SYNONYMS
from rk_system.templates import card_template
from rk_system import config, template_registry

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "out")
os.makedirs(OUT, exist_ok=True)
TPL_DIR = config.TEMPLATE_DIR

NAVY = "1F4E79"
LIGHT = "DCE6F1"
BORDER = Border(*[Side(style="thin", color="BFBFBF")] * 4)


def style_sheet(ws, widths, header_row=1, wrap_cols=()):
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    for cell in ws[header_row]:
        cell.font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    for row in ws.iter_rows(min_row=header_row + 1):
        for cell in row:
            cell.font = Font(name="微软雅黑", size=9.5)
            cell.border = BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=(cell.column in wrap_cols))
    ws.freeze_panes = ws.cell(header_row + 1, 1)
    ws.sheet_view.showGridLines = False


def fit_rows(ws, widths, wrap_cols, base=14):
    """按列宽估算中文换行行数，设置行高，避免导出时文字压行。"""
    from math import ceil
    for row in ws.iter_rows(min_row=2):
        lines = 1
        for c in wrap_cols:
            v = row[c - 1].value
            if v in (None, ""):
                continue
            per = max(4, int(widths[c - 1] / 2))
            n = sum(max(1, ceil(len(seg) / per)) for seg in str(v).split("\n"))
            lines = max(lines, n)
        ws.row_dimensions[row[0].row].height = max(18, base * lines + 4)


# ---------------------------------------------------------------- 模板登记表
def _header_row(ws):
    for r in range(1, 5):
        vals = [c for c in ws[r] if c.value not in (None, "")]
        if len(vals) >= 3:
            return vals
    return [c for c in ws[1] if c.value not in (None, "")]


def registry():
    rows = []
    by_file = {t["file"]: tid for tid, t in template_registry.TEMPLATES.items()}
    for f in sorted(os.listdir(TPL_DIR)):
        if not f.endswith(".xlsx") or f.startswith("~$"):
            continue
        p = os.path.join(TPL_DIR, f)
        tid = by_file.get(f)
        if tid:
            p = template_registry.template_meta(tid)["path"]
        sheets, fields, required, note = [], 0, None, ""
        try:
            wb = load_workbook(p, data_only=True)
            sheets = wb.sheetnames
            ws = wb.worksheets[0]
            header = _header_row(ws)
            fields = len(header)
            required = sum(1 for c in header
                           if c.fill and c.fill.fill_type and str(c.fill.fgColor.rgb).upper() == "FFFF0000")
            wb.close()
        except Exception:
            try:
                wb = load_workbook(p, data_only=True, read_only=True)
                sheets = wb.sheetnames
                header = []
                for r in range(1, 5):
                    vals = [v for v in next(wb.worksheets[0].iter_rows(
                        min_row=r, max_row=r, values_only=True)) if v not in (None, "")]
                    if len(vals) >= 3:
                        header = vals
                        break
                fields = len(header)
                note = "文件含非法字符，仅能只读解析，样式需另存后统计"
                wb.close()
            except Exception as e:
                note = f"文件损坏，无法读取（{type(e).__name__}），需用 Excel/WPS 另存后核验"
        category = f.split("_", 1)[-1].replace(".xlsx", "")
        if tid:
            try:
                template_registry.template_info(tid)
                support, why = "已支持（多模板）", "按资产分类路由/拆分生成"
                if tid in ("infra_traffic", "infra_water", "infra_municipal", "infra_other",
                           "gov_reserve", "housing", "ppp"):
                    why += "（按分类关键词路由，特有字段待补）"
            except Exception:
                support, why = "不可用（源模板损坏）", "需用 Excel/WPS 另存后提供"
        elif f.startswith("13_1"):
            support, why = "附属卡", "保障性住房附属信息卡，暂未单独生成"
        elif f.startswith("4_"):
            support, why = "已支持（第一期）", "设备及家具卡，已用 3 个样本验证"
        elif f.startswith(("5_", "6_专利")):
            support, why = "二期扩展", "图书卡 / 无形资产卡，复用现有引擎"
        elif f.startswith("导数模板"):
            support, why = "参考文档", "填写说明，不是信息卡模板"
        else:
            support, why = "未支持", "待排期"
        others = "、".join(sheets[1:]) if len(sheets) > 1 else ""
        rows.append([len(rows) + 1, category, f, sheets[0] if sheets else "", fields,
                     required if required is not None else "—",
                     others, support, why + (("；" + note) if note else "")])

    wb = Workbook()
    ws = wb.active
    ws.title = "模板登记"
    ws.append(["序号", "模板类别", "模板文件", "主工作表", "表头字段数", "红色必填列数",
               "其他工作表", "系统支持状态", "说明"])
    for r in rows:
        ws.append(r)
    style_sheet(ws, [6, 26, 44, 26, 10, 12, 46, 16, 40], wrap_cols=(2, 3, 4, 7, 9))
    fit_rows(ws, [6, 26, 44, 26, 10, 12, 46, 16, 40], (2, 3, 4, 7, 9))
    ws.row_dimensions[1].height = 30
    for row in ws.iter_rows(min_row=2):
        if row[7].value and "已支持" in row[7].value:
            row[7].fill = PatternFill("solid", fgColor="E2F5E9")
        elif row[7].value == "二期扩展":
            row[7].fill = PatternFill("solid", fgColor="FFF4D6")
        elif row[7].value == "未支持":
            row[7].fill = PatternFill("solid", fgColor="F2F2F2")
    p = os.path.join(OUT, "模板登记表.xlsx")
    wb.save(p)
    return p


# ---------------------------------------------------------------- 字段映射表
RULES = {
    "单位资产编号": ("留空", "", "由财政/资产系统生成，不由本系统填写", "（空）"),
    "政府会计科目": ("固定默认", "", "全部填「固定资产」", "固定资产"),
    "资产分类": ("输入表/知识库", "国标分类、资产分类、分类编码、分类、类别",
             "优先用输入表国标分类列；再识别源表未命名的分类提示列（如“设备类/家具用具类”“其他厨卫用具”→国标末级）；"
             "再按名称→分类、分节→分类知识库；仍判定不了的由AI按国标2022末级候选判断并保存；仍失败进入待补全",
             "A05020199-其他厨卫用具"),
    "资产名称": ("输入表", "名称、设备名称、资产名称、产品名称、项目内容、品名",
             "去换行、去首尾空格；「合计/小计/税额」等汇总行自动跳过", "拖把池"),
    "数量": ("输入表", "数量", "数值；缺失→待补全；相同物品（名称/规格/单位/单价一致）合并数量", "11"),
    "项目代码": ("客户提供/台账推荐", "",
             "按单位名从 134 个单位历史台账推荐 Top1，客户可覆盖；21 位数字，历史也接受 4403",
             "440311221021501000017"),
    "数量计量单位": ("输入表", "数量计量单位、计量单位、单位",
                 "缺失→待补全", "台"),
    "采购组织形式": ("固定默认", "", "全部填「部门集中采购」", "部门集中采购"),
    "取得方式": ("固定默认", "", "全部填「新购」", "新购"),
    "取得日期": ("客户提供/入固单", "验收日期、取得日期、到货日期、入库日期、日期",
             "客户提供或入固单自动识别；写成真日期单元格，格式 yyyy-mm-dd", "2026-01-30"),
    "资产用途": ("固定默认", "", "全部填「209000-其他」", "209000-其他"),
    "投入使用日期": ("系统计算", "", "等于取得日期", "2026-01-30"),
    "配置批准单位": ("固定默认", "", "全部填「本单位」", "本单位"),
    "价值类型": ("固定默认", "", "全部填「历史成本」", "历史成本"),
    "资产原值（元）": ("输入表/计算", "总价、价格、金额、总金额、合计",
                 "优先取总价；缺失时=单价×数量；相同物品合并时原值（总价）求和", "4180"),
    "财政拨款（元）": ("系统计算", "", "等于资产原值（历史做法全额财政拨款）", "2586"),
    "非财政拨款（元）": ("固定默认", "", "全部填 0", "0"),
    "记账日期": ("留空", "", "资产系统记账时生成", "（空）"),
    "记账凭证号": ("留空", "", "资产系统记账时生成", "（空）"),
    "折旧/摊销状态": ("固定默认", "", "全部填「提折旧」", "提折旧"),
    "初始折旧日期": ("留空", "", "资产系统按折旧规则生成", "（空）"),
    "折旧/摊销年限（月）": ("系统计算", "", "仅分类 A05040499 填 60，其余留空由系统计算", "60"),
    "月折旧/摊销额（元）": ("留空", "", "资产系统计算", "（空）"),
    "残值率": ("留空", "", "按财政规定由系统计算", "（空）"),
    "已提折旧/摊销月数": ("留空", "", "资产系统计算", "（空）"),
    "累计折旧/摊销（元）": ("留空", "", "资产系统计算", "（空）"),
    "财务负责人": ("留空", "", "按单位实际填写", "（空）"),
    "资产状态": ("固定默认", "", "全部填「在用」", "在用"),
    "使用责任主体": ("固定默认", "", "全部填「单位」", "单位"),
    "使用部门": ("输入表/默认", "使用部门、部门", "取输入表；缺失时=管理部门", "党务校务办"),
    "管理部门": ("客户提供", "管理部门", "客户提供；台账历史组合只作候选提示，不自动填", "后勤处"),
    "使用人": ("输入表/默认", "使用人", "取输入表；缺失填「公用」", "公用"),
    "管理人": ("客户提供", "管理人、管理责任人", "客户提供；台账历史组合只作候选提示", "谢秀冬"),
    "是否共享共用": ("固定默认", "", "全部填「否」", "否"),
    "存放地点": ("客户提供", "存放地点、存放位置、位置", "客户提供（如：厨房）", "厨房"),
    "生产厂家": ("输入表/留空", "厂家、生产厂家、制造商", "输入表有则填", "（空）"),
    "供应商": ("留空", "", "合同信息，按需补", "（空）"),
    "采购合同编号": ("留空", "", "合同信息，按需补", "（空）"),
    "发票号": ("留空", "", "发票信息，按需补", "（空）"),
    "品牌": ("输入表/默认", "品牌、厂家、生产厂家", "输入表有则用；缺失填「无」", "无"),
    "规格型号": ("输入表", "规格型号、规格、型号、技术参数、配置",
             "取第一段规格并清洗；只保留含型号的附加段；缺失填「常规」", "长1000*宽500*高600"),
    "产品序列号": ("留空", "", "按需补", "（空）"),
    "保修截止日期": ("留空", "", "按需补", "（空）"),
    "备注": ("输入表/计算", "备注", "输入有则用；合并后数量>1且无输入备注时自动写「单价X元」", "单价850元"),
}


def mapping():
    cols = card_template()["columns"]
    required = set(card_template()["required"])
    assert set(cols) == set(RULES), (set(cols) - set(RULES), set(RULES) - set(cols))
    wb = Workbook()
    ws = wb.active
    ws.title = "字段映射"
    ws.append(["序号", "信息卡字段", "必填", "数据来源", "输入表同义词（可识别）",
               "取值规则", "示例"])
    for i, c in enumerate(cols, 1):
        src, syn, rule, example = RULES[c]
        ws.append([i, c, "是" if c in required else "", src, syn, rule, example])
    style_sheet(ws, [6, 22, 6, 14, 34, 62, 26], wrap_cols=(5, 6, 7))
    fit_rows(ws, [6, 22, 6, 14, 34, 62, 26], (5, 6, 7))
    ws.row_dimensions[1].height = 30
    for row in ws.iter_rows(min_row=2):
        if row[2].value == "是":
            row[2].fill = PatternFill("solid", fgColor="FDE2E1")
        if row[3].value and "默认" in row[3].value:
            row[3].fill = PatternFill("solid", fgColor="FFF4D6")

    ws2 = wb.create_sheet("输入列同义词")
    ws2.append(["解析字段", "可识别的表头（按优先级）", "说明"])
    meaning = {
        "name": "资产名称", "spec": "规格型号（会清洗）", "brand": "品牌/生产厂家",
        "unit": "计量单位", "qty": "数量", "price": "单价", "total": "总价/金额",
        "cls": "国标分类代码-名称", "user": "使用人", "dept": "使用部门",
        "manager": "管理人", "mgmt_dept": "管理部门", "location": "存放地点",
        "date": "取得/验收/到货日期", "note": "备注", "seq": "序号（忽略）",
    }
    for k, syns in SYNONYMS.items():
        ws2.append([meaning.get(k, k), "、".join(syns), ""])
    style_sheet(ws2, [16, 66, 30], wrap_cols=(2,))

    ws3 = wb.create_sheet("业务规则")
    ws3.append(["规则", "说明"])
    rules = [
        ("固定默认值（设备及家具模板）", "政府会计科目=固定资产；采购组织形式=部门集中采购；取得方式=新购；"
                  "资产用途=209000-其他；配置批准单位=本单位；价值类型=历史成本；非财政拨款=0；"
                  "折旧状态=提折旧；资产状态=在用；使用责任主体=单位；是否共享共用=否；品牌=无"),
        ("多模板默认值", "政府会计科目随模板（设备/房屋/车辆/其他固定资产=固定资产，无形资产/土地使用权=无形资产，"
                    "长期投资/受托代理等按模板）；其他固定资产默认不提折旧；模板特有必填字段拿不到时按字段名列入缺项"),
        ("合并数量规则", "相同物品（名称、规格、单位、单价一致）的源行合并为一行：数量求和、原值（总价）求和；"
                 "单价不同的不合并；数量不再强制拆成 1，也不再按分类/50 件限制拆行"),
        ("折旧年限", "仅分类 A05040499 填 60 个月，其余留空由财政系统按分类计算"),
        ("使用部门缺失", "使用部门=管理部门；使用人缺失时=公用"),
        ("备注", "合并后数量>1且输入无备注时自动写「单价X元」；输入表备注优先"),
        ("项目代码", "单位历史项目代码 Top1 推荐（134 单位台账），客户新项目可覆盖；4403 是历史被接受做法"),
        ("部门/管理人/日期", "必须由客户提供（入固单里有则自动识别），总表只能给候选提示，不能自动填"),
        ("待补全", "日期/部门/管理人/项目代码/存放地点、数量/单位/分类/原值缺失，或分类无法判定时，列入「待补全清单」随卡发出；可一键复制"),
        ("多格式输入", "支持 zip/rar 内的 xlsx/xls/pdf/图片：xlsx/xls 本地规则解析（支持两级表头合并）；PDF/图片统一交当前配置的视觉模型（DeepSeek）识别，不再使用本地 OCR"),
        ("工作台/模型", "对话任务持久化，可新开对话并行处理；AI 助手可接 DeepSeek 等 OpenAI 兼容模型，需人工允许才发送任务摘要；"
                  "AI 可从聊天提取项目参数填入②区，也可按国标分类判定资产分类（需人工复核）"),
        ("分类知识", "名称→分类、分节→分类 知识库来自已完成项目学习；冲突保留旧值；AI判定结果保存在 ai_class_map.json（人工知识优先）"),
        ("多模板路由", "A0203→车辆；A01→房屋/土地（A0103土地）；A02其余/A05→设备及家具；A03→文物文化；"
                   "A04/A06/A07→其他固定资产；A08→无形资产/土地使用权；A09→长期投资；A10→受托代理；"
                   "分类文本含公共基础设施/政府储备物资/保障性住房/PPP时按关键词路由"),
        ("模板特有字段", "源表有对应列按列名直接填入；源表没有的由 AI 从物品资料提取，预览浅蓝高亮并标“AI提取需复核”，"
                    "生成结果给复核清单；无依据的仍列入缺项；缓存 data/ai_field_map.json"),
        ("非资产费用行平摊", "名称含安装调试/安装费/调试费/质保/保修/售后/运费/运输费/搬运费/培训费/服务费/维护费/维修费/检测费/验收费/税费/税金/手续费/技术服务费，"
                       "或备注写明平摊/分摊且无有效资产分类的行：金额按清单内资产原值占比平摊，原值/财政拨款增加、备注追加“平摊其他费用X元”，"
                       "费用行本身不单独生成卡；不能跳过"),
        ("校验", "按指定模板校验：必填、枚举、国标分类格式、金额勾稽（财政+非财政=原值）、日期类型、项目代码长度"),
    ]
    for r in rules:
        ws3.append(list(r))
    style_sheet(ws3, [18, 110], wrap_cols=(2,))

    ws4 = wb.create_sheet("多模板路由")
    ws4.append(["顺序", "模板ID", "模板名称", "模板文件名", "主工作表", "当前可读", "分类/路由说明"])
    routes = {
        "land": "A0103* 土地（A01 里的土地）", "building": "A01* 房屋和构筑物（非 A0103）",
        "vehicle": "A0203* 车辆", "device": "A02* 其余设备、A05* 家具和用具",
        "other_fixed": "A04* 图书档案、A06* 特种动植物、A07* 物资",
        "intangible": "A08* 无形资产（非 A08040101）", "land_use": "A08040101 土地使用权",
        "infra_traffic": "分类文本含“交通公共基础设施”", "infra_water": "分类文本含“水利公共基础设施”",
        "infra_municipal": "分类文本含“市政公共基础设施”", "infra_other": "分类文本含“其他公共基础设施”",
        "gov_reserve": "分类文本含“政府储备物资”或 B 开头", "culture": "A03* 文物和陈列品",
        "housing": "分类文本含“保障性住房”", "long_invest": "A09* 对外投资",
        "ppp": "分类文本含 PPP 项目", "entrusted": "A10* 受托代理资产",
    }
    for tid in template_registry.ordered_ids():
        t = template_registry.TEMPLATES[tid]
        try:
            template_registry.template_info(tid)
            avail = "可读取"
        except Exception:
            avail = "不可读（需另存）"
        ws4.append([t["order"], tid, t["display"], t["file"], t["sheet"], avail, routes.get(tid, "")])
    style_sheet(ws4, [8, 16, 30, 46, 30, 18, 74], wrap_cols=(3, 4, 5, 7))

    p = os.path.join(OUT, "字段映射表.xlsx")
    wb.save(p)
    return p


# ---------------------------------------------------------------- 资料清单模板
def checklist_docx():
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(1.8)
    sec.left_margin = sec.right_margin = Cm(2.0)

    style = doc.styles["Normal"]
    style.font.name = "宋体"
    style.font.size = Pt(10.5)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    def para(text, size=10.5, bold=False, color=None, align=None, space_after=4):
        p = doc.add_paragraph()
        run = p.add_run(text)
        run.bold = bold
        run.font.size = Pt(size)
        run.font.name = "宋体"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
        if color:
            run.font.color.rgb = RGBColor(*color)
        if align:
            p.alignment = align
        p.paragraph_format.space_after = Pt(space_after)
        return p

    para("入库信息卡资料清单（设备及家具资产）", 16, True, (0x1F, 0x4E, 0x79),
         WD_ALIGN_PARAGRAPH.CENTER, 2)
    para("请随资产清单一起提供以下四项信息，信息卡其余字段由系统按历史规则自动生成。",
         10.5, False, (0x55, 0x55, 0x55), WD_ALIGN_PARAGRAPH.CENTER, 10)

    rows = [
        ("① 项目", "□ 新项目　代码：____________　名称：____________\n"
                 "□ 沿用历史项目：____________________________"),
        ("② 使用部门 / 管理人", "使用部门：____________________________\n"
                          "管理人：______________________________"),
        ("③ 存放地点", "____________________________________（如：厨房、体育器材室）"),
        ("④ 到货 / 验收日期", "20____ 年 ____ 月 ____ 日　（同时作为取得日期、投入使用日期）"),
    ]
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.columns[0].width = Cm(4.2)
    table.columns[1].width = Cm(12.8)
    hdr = table.rows[0].cells
    for cell, text in zip(hdr, ("资料项", "填写内容")):
        cell.text = ""
        p = cell.paragraphs[0]
        r = p.add_run(text)
        r.bold = True
        r.font.size = Pt(10.5)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell._tc.get_or_add_tcPr().append(_shade("1F4E79"))
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for label, content in rows:
        cells = table.add_row().cells
        cells[0].text = ""
        cells[0].paragraphs[0].add_run(label).bold = True
        cells[1].text = ""
        for j, line in enumerate(content.split("\n")):
            p = cells[1].paragraphs[0] if j == 0 else cells[1].add_paragraph()
            p.add_run(line)
            p.paragraph_format.space_after = Pt(2)
    for row in table.rows:
        row.cells[0].width = Cm(4.2)
        row.cells[1].width = Cm(12.8)

    para("", 6)
    para("请随附的资产清单（Excel，一行一件）", 11, True, (0x1F, 0x4E, 0x79), space_after=2)
    bullets = [
        "Excel 格式，一行一件资产，至少包含：名称、规格型号、单位、数量、单价、总价；",
        "如有「国标分类」列（形如 A05020199-其他厨卫用具）请保留，可显著减少人工确认；",
        "同一规格多件可合并一行并注明数量；金额请与合同/发票保持一致；",
        "如有入固单、送货单、合同分类表，一并提供，系统会自动识别部门、管理人、地点和日期。",
    ]
    for b in bullets:
        p = doc.add_paragraph(style="List Bullet")
        run = p.add_run(b)
        run.font.size = Pt(10)
        run.font.name = "宋体"
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    para("", 6)
    para("不需要提供", 11, True, (0x1F, 0x4E, 0x79), space_after=2)
    para("资产编号、折旧年限、月折旧额、累计折旧、记账日期等系统生成字段无需填写；"
         "项目代码、部门、管理人、地点、日期这四项必须由学校确认，系统只能给历史候选提示。",
         10, False, None, space_after=2)

    para("", 6)
    t = doc.add_table(rows=1, cols=2)
    t.style = "Table Grid"
    t.autofit = False
    t.columns[0].width = Cm(4.2)
    t.columns[1].width = Cm(12.8)
    cells = t.rows[0].cells
    cells[0].text = ""
    r = cells[0].paragraphs[0].add_run("回传方式")
    r.bold = True
    cells[1].text = "联系人：____________　电话：____________　邮箱：____________"
    for cell in cells:
        cell.width = Cm(6.3) if cell is cells[0] else Cm(10.7)

    para("", 6)
    para("入库信息卡自动回填系统 · 第一期　｜　本页可复印使用",
         8.5, False, (0x88, 0x88, 0x88), WD_ALIGN_PARAGRAPH.CENTER)

    p = os.path.join(OUT, "资料清单模板.docx")
    doc.save(p)
    return p


def _shade(color):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    el = OxmlElement("w:shd")
    el.set(qn("w:val"), "clear")
    el.set(qn("w:color"), "auto")
    el.set(qn("w:fill"), color)
    return el


if __name__ == "__main__":
    for p in (registry(), mapping(), checklist_docx()):
        print("生成:", p, os.path.getsize(p), "字节")
