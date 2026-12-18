# 入库信息卡自动回填工作台（rk-system）

面向学校资产入库场景的本地 Web 工作台：上传采购清单、压缩包、PDF 或图片，自动识别入库物品与资产分类，按资产分类路由到对应的资产信息卡模板，生成前预览和人工修正，生成 Excel 信息卡并校验/列出缺项；还提供 AI 助手、任务对话和 PDF/图片辅助工具。

> 本项目为内部业务工具。仓库内含原使用单位的历史分类字典和单位字典（仅用于查询提示），请勿公开传播运行数据或模型 API Key。

## 主要能力

- **输入解析**：`.xlsx` 本地规则解析；`.xls` 转换后解析；`.zip` / `.rar` 内的清单/合同/图片批量解析；PDF 与图片交给当前配置的视觉大模型（OpenAI 兼容接口）识别，不再调用本地 OCR。
- **分类与路由**：读取源表分类、名称/分节知识库、AI 分类补判，自动匹配 17 张资产信息卡模板；物品可人工修正国标末级分类或手动指定模板。
- **模板拆分**：同一份清单可拆成多套模板：`A0203*`→车辆、`A02*/A05*`→设备及家具、`A04/A06/A07`→其他固定资产、`A08*`→无形资产等；每套模板单独生成一张 Excel 卡、单独下载。
- **资产业务规则**：相同物品（名称/规格/单位/单价一致）合并数量；非资产费用（安装调试/质保/运费等）按原值比例平摊；设备+配套软件（如“智能云秤 + 智能云秤系统”）按名称相似度自动捆绑合并。模板样式保持不变，只往模板单元格填值。
- **生成前预览**：按模板分组查看最终信息卡行；缺项可一键复制；AI 提取的模板特有字段浅蓝高亮、在预览内复核编辑并确认；预览不写文件、不占下载。
- **生成与校验**：生成后自动校验必填、枚举、金额勾稽、国标分类、日期等；缺项清单可发送企业微信群机器人（配置 `RK_WEBHOOK`）。
- **工作台**：多对话任务、独立的参数/聊天记录/缺项/生成结果；搜索、状态筛选、导出备份；**右键对话→「删除对话」**（删除前确认可设置）。
- **模型设置**：支持 OpenAI 兼容接口（DeepSeek/百度千帆/Ollama 等），可新增、激活、测试连接；API Key 只保存本机 `out/model_config.json`，不回传页面；云端模型需显式勾选允许发送。
- **侧边工具**：PDF 转 PNG zip（支持页码范围与 dpi）、PDF 直接识别文字、多图 OCR、识别文字复制/导出 TXT。

## 快速开始（Windows / Python 3.12）

```powershell
git clone https://github.com/hdf-cmd/rk-system.git
cd rk-system
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt

$env:PYTHONIOENCODING = 'utf-8'
python -m rk_system.web
```

打开 <http://127.0.0.1:8765>。其他系统：

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
PYTHONIOENCODING=utf-8 python -m rk_system.web
```

首次打开后，点右上角「设置」→「模型设置」填写 Base URL、模型名、API Key，并勾选「允许把当前任务内容发送到该模型（云端）」；不配置模型也可以本地解析 Excel 和生成设备模板卡，但 PDF/图片识别、AI 分类补判、AI 助手需要模型。模型方案与界面设置保存在本机运行目录的 `out/model_config.json`、`out/app_settings.json`；**这两个文件不要提交到仓库**。

## 配置项（环境变量）

不设置时全部使用仓库内的默认路径，检出即可用：

| 环境变量 | 默认值 | 说明 |
|---|---|---|
| `RK_PORT` | `8765` | Web 端口 |
| `RK_OUT_DIR` | `rk_system/out` | 运行时数据：任务/聊天记录、上传文件、生成卡、设置、模型 Key、缓存。**必须排除出版本控制** |
| `RK_DATA_DIR` | `rk_system/data` | 知识字典目录（分类/单位） |
| `RK_TEMPLATE_DIR` | `rk_system/templates` | 资产信息卡模板目录 |
| `RK_GB_CODE_FILE` | `rk_system/data/固定资产等资产基础分类与代码（国标2022版).xlsx` | 国标资产分类源表 |
| `RK_UNIT_PROJECT_CODES` | `rk_system/data/unit_project_codes.json` | 单位→历史项目代码候选 |
| `RK_UNIT_DEPARTMENTS` | `rk_system/data/unit_departments.json` | 单位→历史部门/管理人候选 |
| `RK_UNIT_ALIASES` | `rk_system/data/unit_aliases.json` | 单位别名（如园区简称→台账单位） |
| `RK_COMPLETED_ROOT` | `rk_system/samples` | 预留样本目录（Web 主流程不用） |
| `RK_WEBHOOK` | 空 | 企业微信群机器人 webhook；不设置则不推送缺项提醒 |
| `RK_NODE`、`RK_DOC_CLI` | 自动探测 | `.xls` 转 `.xlsx` 的 Node 与 LibreOffice Kit CLI（可选） |

文件夹路径支持 `RK_*_DIR`/`*_FILE` 的绝对路径；队列/生成结果都保存在 `RK_OUT_DIR`，多个实例不要共用同一个 `RK_OUT_DIR`（任务存储是本地 JSON，只适合单进程）。

## 数据与模板

- **模板 17 张**（`rk_system/templates/`）：模板主表头、红色必填列由程序动态读取。`rk_system/templates_fixed/` 优先于 `templates/` 被使用（已放入修复后的 `7_交通公共基础设施资产信息卡.xlsx`）。
- 目前 `1_土地`、`6_1土地使用权`、`12_文物` 三个源模板文件损坏，程序会在预览中标记“模板不可用/需补充”，不影响其他模板生成；可在「设置→模板管理」上传对应版本的 xlsx 覆盖，或直接把文件放进 `rk_system/templates_fixed/`。模板文件名、工作表名、路由见 `rk_system/template_registry.py`。
- **字典与示例数据**：`rk_system/data/` 的分类映射和 `unit_*` 单位字典来自原使用单位的历史台账（已脱去文件，仅保留聚合字典）。接入其他地区/单位时请用 `RK_*` 环境变量替换为自己的数据字典；原文件格式可直接参考 JSON 结构。
- `rk_system/docs/` 有模板登记表、字段映射表、资产分类清单、工作台与模型接入说明。

## 目录结构

```text
rk_system/
  web.py                 本地 Web 服务（标准库 http.server）+ 页面/API
  pipeline.py            分类、多模板分组、行生成、缺项、费用平摊、捆绑规则
  template_registry.py   17 张模板登记、分类→模板路由、模板安装
  templates.py           读取模板列/必填/枚举、国标分类字典
  archive.py             压缩包/多格式解析与磁盘解析缓存
  parse_input.py         表格解析（表头/同义词/两级表头/分类）
  table_parse.py         PDF 文字片段辅助 / 表格还原
  llm.py                 OpenAI 兼容模型调用（视觉识别、分类、聊天、AI 字段）
  fill.py, validate.py   复制模板填值、生成后校验
  workbench.py           任务/对话 JSON 存储
  config.py              路径/默认值（支持 RK_* 环境变量）
  pdf_tools.py           PDF → PNG zip
  convert.py             .xls → .xlsx 适配（LibreOffice Kit）
  notify.py              企业微信 webhook
  data/                  分类/单位字典、国标分类源表
  templates/             17 张模板（3 张损坏，见上）
  templates_fixed/       已修复模板优先目录
  docs/                  业务/字段/模板说明与文档
  tools/                 可选文档生成脚本
README.md
INTEGRATION.md           对接 API 说明
requirements.txt
.gitignore
```

## 对接其他工作台（API 概览）

页面和 API 同源，对接不需要驱动页面，直接调 HTTP JSON API。典型流程：

1. `POST /api/upload`（multipart `file`）→ `{path, name, size}`；
2. `POST /api/parse`（表单含 `path`、可选 `sheet`/`task_id`/`unit_kw`/`project_code`/`date`/`dept`/`use_dept`/`manager`/`user`/`location`）→ 解析物品、分组、缺项、`task_id`；
3. `POST /api/preview`（同上）→ 每张模板最终行预览（只读）；
4. `POST /api/generate`（同上）→ 生成 Excel，返回 `generated[]`，每张卡的下载地址是 `GET /download/{id}`。

详细的请求/响应字段、任务管理、模板/模型/设置接口和注意事项见 [INTEGRATION.md](INTEGRATION.md)。

**安全提示**：内置服务只监听 `127.0.0.1:8765`，没有登录/权限体系，默认不应对公网直接暴露。团队其他机器或工作台接入时，建议放在同一内网/VPN，前面加带鉴权的反向代理或通过受控网关转发；不要直接改动 `web.py` 的监听地址后裸奔上线。

## 已知限制

- 3 张模板文件损坏（见上），需要用户补充/上传。
- `.7z` 暂不支持；`.rar` 读取依赖 Windows `tar.exe`（或系统带 libarchive 的 tar）；`.xls` 转换依赖 Node + DSH 自带 LibreOffice Kit（可用 `RK_NODE`/`RK_DOC_CLI` 指定；也可先另存为 `.xlsx`）。
- PDF 页面/图片识别、分类补判等依赖已配置的视觉模型；模型结果需要人工复核。没有模型 Key 时系统仍能处理 `.xlsx` 的规则解析和设备模板生成。
- 任务/对话存储为本地 JSON，单进程使用；不要多实例共享同一 `RK_OUT_DIR`。
- 未随仓库发布原开发机的真实验收脚本、测试截图和真实学校样本（避免把客户数据/本机路径带到 GitHub）。
