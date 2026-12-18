# 对接说明（HTTP API）

内置 Web 服务同时提供页面与 HTTP API。页面和 API 同源，其他工作台可以直接调用 HTTP API，不需要驱动页面。

- 默认地址：`http://127.0.0.1:8765`
- 配置方式：启动时设 `RK_PORT` 可换端口；占位符用 `{base}` 表示该地址。
- 绝大多数 `POST` 接受表单（`application/x-www-form-urlencoded` 或 multipart）；**只接受 JSON** 的接口会在下表中注明，必须带 `Content-Type: application/json`。
- 成功返回 JSON；失败返回 `{"error": "..."}` 和非 2xx 状态码。

> 内置服务没有登录/权限校验且只监听 `127.0.0.1`。如果团队的工作台在另一台机器或另一个浏览器应用，请通过带鉴权的内网网关/反向代理转发（若浏览器跨域直连，还要处理 CORS），不要把内置端口直接暴露到公网。

## 1. 一条标准流程

输入文件先上传，之后用返回的 `path` 做解析、预览和生成。如需把结果绑定到某个对话，先用 `/api/tasks/new` 建任务，请求里带上 `task_id`。

### ① 上传文件

`POST {base}/api/upload`（multipart，字段名 `file`）

```text
→ {"path": ".../rk_system/out/upload_1a2b3c4d.xlsx", "name": "厨房清单.xlsx", "size": 11741}
```

### ② 解析

`POST {base}/api/parse`（表单）

| 字段 | 说明 |
|---|---|
| `path` | 上传返回的 `path`（也可以直接传 multipart `file`） |
| `task_id` | 可选；来自 `/api/tasks/new` 或已有任务 |
| `sheet` | 可选；Excel 工作表名，空则自动 |
| `unit_kw`、`project_code`、`date`、`dept`、`use_dept`、`manager`、`user`、`location` | 可选；项目参数（`date` 用 `YYYY-MM-DD`），同一次解析时传给各组预览。`dept`=管理部门；`use_dept`=使用部门（留空时用源表识别值，否则同管理部门） |

返回的关键字段：

- `task_id`、`path`、`raw_count`、`items`、`groups[]`、`total_items`
- `missing[]`、`missing_text`（缺项展示/可复制文本）
- `fee_rows[]`（非资产费用及平摊状态）、`bundles[]`（设备+系统捆绑结果）
- `warnings[]`、`files[]`、`params` 等

每个 `groups[]` 含 `template_id`、`template_name`、`available`、`error`、`row_count`、`item_count`、`preview[]`（物品行）、`missing[]`；模板不可用时 `available=false`。

### ③ 生成前预览（可选，只读）

`POST {base}/api/preview`（表单，字段同 `/api/parse`）

```text
→ {"groups": [{
      "template_id": "device", "template_name": "设备及家具资产信息卡",
      "available": true, "error": null,
      "columns": ["单位资产编号", "..."],
      "rows": [[...], [...]],                 // 按 columns 顺序排列的最终卡片值
      "row_keys": ["e81140aec1650d56", "..."], // 每行物品 key：用于人工修正
      "row_ai_fields": [["品牌", "..."]],      // 该行由 AI 提取、待复核的字段
      "row_count": 10, "item_count": 10,
      "preview": [{"name": "...", "qty": 1, "value": 1234.5, "cls": "..."}],
      "missing": ["项目代码", "..."], "missing_text": "...",
      "ai_fields": {"资产类别": ["物品名"]}
   }],
   "items": [...], "bundles": [...], "fee_rows": [...],
   "missing": [...], "missing_text": "...", "total_items": 10}
```

预览不写 Excel、不占下载入口。`rows` 是最终写入模板的单元格值；`columns` 是模板第一行的表头顺序。

### ④ 生成 Excel 信息卡

`POST {base}/api/generate`（表单，字段同 `/api/parse`；推荐带 `task_id`）

```text
→ {"generated": [
      {"id": "a1b2c3d4e5", "name": "厨房清单_设备及家具资产信息卡.xlsx",
       "template_id": "device", "template_name": "设备及家具资产信息卡",
       "rows": 10, "missing": [...], "validation": {...}, "ai_fields": {...}}
    ],
   "missing": [...], "missing_text": "...", "task_id": "..."}
```

每套模板生成一张卡；用 `GET {base}/download/{id}` 单独下载。响应 `generated[]` 的 `id` 也支持 `<a download>` 直接下载。任务（`task_id`）会持久化 `generated_files`、`params`、`generated_params`、`status` 等，`GET /api/tasks/{task_id}` 可恢复预览/聊天/生成结果。

## 2. 任务与人工修正

| 方法与路径 | 说明 |
|---|---|
| `GET /api/tasks` | 任务摘要列表（`id`、`name`、`status`、`unit_kw`、`item_count`、`generated_count` 等） |
| `POST /api/tasks/new`（JSON `{}`） | 新建空白对话，返回 `id` + 更新后的列表 |
| `GET /api/tasks/{task_id}` | 任务完整加载：解析、分组、聊天、生成文件等；已上传文件丢失时返回 404 |
| `POST /api/tasks/params`（JSON） | `{task_id, params:{unit_kw,project_code,date,dept,use_dept,manager,user,location}}`，参数自动保存 |
| `POST /api/tasks/rename`（JSON） | `{task_id, name}` |
| `POST /api/tasks/delete`（JSON） | `{task_id}`；同时清理该任务上传文件、生成文件 |
| `POST /api/tasks/delete_many`（JSON） | `{task_ids:[...]}`；页面已不暴露入口，接口保留 |
| `GET /api/tasks/export` | 下载整个 `workbench_tasks.json`（不含二进制文件） |
| `POST /api/tasks/item_override`（JSON） | `{task_id, key, cls, template_id}`：改物品分类（必须 `编码-名称` 且为国标末级）或指定模板；`cls`/`template_id` 传空表示清除 |
| `POST /api/tasks/field_override`（JSON） | `{task_id, overrides:{row_key:{字段名:值}}}`：保存 AI 提取字段的人工复核；值传空清除 |

示例：把某物品改成其他普通图书并套“其他固定资产信息卡（图书等）”：

```json
POST /api/tasks/item_override
{"task_id":"...", "key":"e81140aec1650d56",
 "cls":"A04010199-其他普通图书", "template_id":"other_fixed"}
```

> `row_keys` 来自 `/api/preview` 的 `row_keys`（也等于 `items[].key`）；`field_override` 的字段名使用预览的 `columns` 表头。

## 3. 模板、模型与设置

| 方法与路径 | 说明 |
|---|---|
| `GET /api/templates` | 17 张模板的可用性、列数/必填数、路由提示 |
| `POST /api/templates/upload`（JSON） | `{template_id, path}`；`path` 是 `/api/upload` 的 xlsx 模板上传结果。校验工作表/表头后写入 `templates_fixed/` 并立即生效 |
| `GET /api/models` | 模型方案（只返回 `has_key`，不返回 API Key） |
| `POST /api/models/save`（JSON） | 保存/激活方案：`id,name,base_url,model,allow_cloud`，可选 `api_key`（留空不改） |
| `POST /api/models/add` / `activate` / `test`（JSON） | 新增、激活、测试连接 |
| `POST /api/ai/chat`（JSON） | `{task_id, message, include_context}`；当前对话的聊天/参数助手 |
| `POST /api/ai/clear`（JSON） | `{task_id}` 清空本对话聊天 |
| `GET /api/settings` / `POST /api/settings`（JSON） | 读/写 `out/app_settings.json`；首次为 `null`，页面首次加载会按浏览器本地设置写入 |
| `GET /api/units?kw=...` | 历史项目代码/部门/管理人候选（来自 `rk_system/data/unit_*.json`） |

## 4. 侧边工具与文件

- `POST /api/tool/pdf-to-images`（表单 `path,dpi,pages`）：PDF 转 PNG zip，返回 `download`、`count`、`pages`、`total_pages`。
- `POST /api/tool/pdf-ocr`（表单 `path,dpi,pages`）：直接返回视觉模型识别文本，不生成文件。
- `POST /api/tool/image-ocr`（表单 `path`）：单张图片识别文本。
- `GET /files/classification.xlsx`：下载国标资产分类清单。
- `GET /download/{id}`：信息卡或工具 zip。

`pages` 示例：空=全部、`1-3,5`、`2`；dpi 范围：PDF 转图片 72–300、PDF OCR 72–250。

## 5. 对接注意事项

1. **单进程**：任务存储是 `out/workbench_tasks.json` + 进程内锁；不要多个实例共用同一个 `RK_OUT_DIR`。
2. **数据目录**：`RK_OUT_DIR` 保存任务、聊天记录、上传件、生成卡、`model_config.json`（API Key）、`app_settings.json` 和缓存。它是私有运行数据，**不要提交到 Git**；备份只需备份该目录（+ 若要保留模板修改则 `templates_fixed/`）。
3. **重启恢复**：任务结果和生成文件都落盘，重启后可恢复；侧边工具 zip 的 `/download/{id}` 只存在进程内存索引，重启后可能失效（需重跑工具）。
4. **模型输出需人工复核**：AI 分类、模板特有字段可能不准确；先看 `/api/preview` 的 `row_ai_fields` 并做 `field_override`，再生成。
5. **金额/项目参数**：`date` 用 `YYYY-MM-DD`；项目参数必须在同一次 `/api/preview|generate` 表单里带上，否则缺项不会消失。
6. **文件路径**：`path` 必须在 `RK_OUT_DIR` 下（由 `/api/upload` 产生），不能指向任意本地文件。
