---
name: connector-suite-dsh
description: |
  读写用户已经打开的 WPS 表格/文字、Excel/Word 文档。
  触发条件：用户说"读一下这个表格/文档""改一下 A1 到 B10""把这个文档排版""在文档里插入一段文字/表格""格式化这个表""保存文档"，或者提到 WPS、Office、Excel、Word、表格、文档并且本机装了连接器插件。
  必须按本技能的标准顺序做：先列文档 → 仅在用户明确授权时绑定 → 再读写 → 写完回读核对。不要跳过绑定直接调读写工具，不要去翻文件系统找文档。
---

# 连接器：读写打开着的 WPS / Office 文档

## 铁律

WPS 工具只用本插件独立名称 `connector_suite_et_*` 和 `connector_suite_wpp_*`（例如 `connector_suite_et_read_range`）。无前缀的旧简写（`et_read_range` / `wpp_read_table` 等）默认**不注册**，调用会找不到工具；只有管理员在插件配置里显式打开 `registerLegacyAliases` 才有。未经用户明确授权，不自动绑定文档。WPS 配置使用 `connector_suite_wps_setup`，只在用户明确要求配置时调用。

1. **先绑定，再读写。** 没绑定的文档，读写工具一律报「没有找到绑定当前对话的在线文档」。
2. **先读，后写。** 写之前必须先读到目标区域的内容和格式，不然不知道往哪写、会覆盖什么。
3. **写完必须回读核对。** 每次写入、格式化、插入之后都要读回来看一眼，确认真的生效了。
4. **绑了多个文档时，每个工具调用都要带 `sessionId`。** 不带会报「多个文档绑定了当前对话，请指定文档」。

## 标准顺序（4 步）

**用户已经在右侧「连接器」面板里点过「绑定」的文档不用再绑**，直接从第 3 步开始。拿不准时先做第 1 步，看文档的 `boundToThisThread`。

### 第 1 步：列出打开着的文档

调 `connector_suite_list_documents`，不传参数。

返回每个文档的 `sessionId` / `host`（`wps` 或 `office`）/ `hostLabel` / `documentName` / `boundToThisThread`（是否已绑到本对话）。

- 用户没指定是哪个文档、且只有一个文档开着 → 直接用那个。
- 有多个、用户也没说是哪个 → **问用户**，不要猜。
- 一个都没检测到 → 告诉用户「没有检测到打开的 WPS 或 Office 文档，请先打开一个」，然后停下。

### 第 2 步：绑定

目标文档的 `boundToThisThread` 是 `false` 时，仅在用户明确授权绑定该文档后调用 `connector_suite_bind_document`，传 `sessionId` 和 `threadTitle`（用对话标题，没有就省略）。否则不要绑定或读写。

绑定是**每个文档各自绑的**，绑新的不会顶掉已经绑好的。要换绑别的文档，直接绑那个就行，不用先解绑。

解绑用 `connector_suite_unbind_document`：带 `sessionId` 只解那一个，不带就把本对话绑的全解掉。

### 第 3 步：读写

按文档类型选工具族。工具名是**下划线 + `connector_suite_` 前缀**写法（`et.read_range` → `connector_suite_et_read_range`）：

| 文档类型 | 工具族 | 例 |
|---|---|---|
| WPS 表格 | `connector_suite_et_*` | `connector_suite_et_read_range` `connector_suite_et_write_range` `connector_suite_et_format_range` |
| WPS 文字 | `connector_suite_wpp_*` | `connector_suite_wpp_read_document_text` `connector_suite_wpp_insert_text` `connector_suite_wpp_apply_style` |
| Excel | `connector_suite_excel_*` | `connector_suite_excel_read_range` `connector_suite_excel_write_blocks` `connector_suite_excel_format_range` |
| Word | `connector_suite_word_*` | `connector_suite_word_read_tables` `connector_suite_word_insert_text` `connector_suite_word_format_paragraphs` |

每族有哪些工具，看工具自己的描述；不确定名字时不要编，先看工具清单。无前缀的旧简写（`et_read_range` 等）默认**不再注册**，照旧名调用会找不到工具。

**绑了多个文档**：`sessionId` 必须带，取第 1 步返回的那个值。

### 第 4 步：核对

写入/格式化之后，用对应的读工具回读，确认内容和格式是预期的。有偏差就改，不要写完就走。

## 常用操作怎么拆

- **改一片单元格**：`connector_suite_et_read_range` 读现状 → `connector_suite_et_write_range` 写值（多块用 `connector_suite_et_write_blocks`，一次调用带格式和公式）→ `connector_suite_et_read_range` 回读。
- **WPS 文字里插入内容**：`connector_suite_wpp_read_document_text` 看现状 → `connector_suite_wpp_insert_text` / `connector_suite_wpp_insert_table` / `connector_suite_wpp_insert_news_article` → `connector_suite_wpp_read_document_text` 回读。
- **统一排版**：`connector_suite_wpp_apply_paragraph_format_by_indexes` 按段落号批量设，或者 `connector_suite_wpp_apply_style` 套样式；表格用 `connector_suite_wpp_format_table` / `connector_suite_wpp_format_table_range`。改完 `connector_suite_wpp_read_paragraph_format` 或 `connector_suite_wpp_read_table_format` 核对。
- **保存**：`connector_suite_et_save_workbook` / `connector_suite_wpp_save_document` / `connector_suite_word_*` 对应的保存工具。**只有用户要求保存时才保存**，不要自动存。

## 环境与连通性

- `connector_suite_status`：两个后台（WPS / Office）连不连得上、当前绑了哪些文档。读写报「后台不可达」时先调它。
- `connector_suite_setup_check`：只检查一键配置做没做（Office 加载项、WPS 加载项、证书）。
- `connector_suite_setup`：真正执行一键配置。这会改 Office / WPS 的加载项配置，**只在用户明确要求配置时才调**，调之前先跑一遍 `setup_check` 把要改什么告诉用户。

## 不要做的事

- 不要跳过第 1 步直接调 `connector_suite_et_read_range` 这类工具。
- 不要为了"确认文档在哪"去翻文件系统、OneDrive 目录或用户的下载文件夹——文档就在用户开着的窗口里。
- 不要在用户没要求时执行保存。
- 不要在没问过用户的情况下自动跑 `connector_suite_setup`。
