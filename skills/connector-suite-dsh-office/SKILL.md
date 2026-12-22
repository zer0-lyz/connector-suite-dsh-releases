---
name: connector-suite-dsh-office
description: |
  只操作微软 Excel 和 Word（不碰 WPS）。当用户明确说 Excel、Word、Office，或者打开的文档 host 是 office 时用。
  触发条件：用户说"Excel 里""Word 文档""这个 xlsx""这个 docx"，或 `connector_suite_list_documents` 返回的 `host` 是 `office`。
  Office 和 WPS 的工具族完全不通（`connector_suite_excel_*`/`connector_suite_word_*` 对 `connector_suite_et_*`/`connector_suite_wpp_*`），用错族工具会直接失败。
---

# Office 连接器：Excel 与 Word

## 和 WPS 的区别

| | Office | WPS |
|---|---|---|
| 表格工具族 | `connector_suite_excel_*` | `connector_suite_et_*` |
| 文字工具族 | `connector_suite_word_*` | `connector_suite_wpp_*` |
| 后台地址 | 127.0.0.1:40261（默认） | 127.0.0.1:40260（默认） |

**两套工具参数不一样、名字不一样，不能互换。**

无前缀的旧简写（`excel_read_range` / `word_read_tables` 等）默认**不注册**，照旧名调用会找不到工具；只有管理员在插件配置里显式打开 `registerLegacyAliases` 才有。

## 标准顺序

1. 调 `connector_suite_list_documents`，找出 `host` 是 `office` 的文档。
2. 尚未绑定时，仅在用户明确授权绑定该文档后调用 `connector_suite_bind_document`（带 `sessionId`）；否则不要绑定或读写。
3. 用 `connector_suite_excel_*` / `connector_suite_word_*` 工具读写；绑了多个文档时每个调用都带 `sessionId`。
4. 写完回读核对。

环境问题先调 `connector_suite_status`，看 Office 那条线是绿是红。

## Excel（`connector_suite_excel_*`）

**读**
- `connector_suite_excel_list_worksheets` — 有哪些工作表
- `connector_suite_excel_read_range` — 读指定区域
- `connector_suite_excel_read_selection` — 读用户当前选中的
- `connector_suite_excel_read_used_range` — 读整张表的已用区域（不知道数据范围在哪时用它）
- `connector_suite_excel_read_named_range` — 按命名区域读
- `connector_suite_excel_find_cells` — 按内容找
- `connector_suite_excel_list_tables` / `connector_suite_excel_list_comments` / `connector_suite_excel_get_column_widths` / `connector_suite_excel_get_data_validation`

**写**
- `connector_suite_excel_write_range` — 写值 / 公式 / 数字格式
- `connector_suite_excel_write_blocks` — **一次调用写多块**，每块可带格式、公式、批注、数据验证。改多处用它；单次同步批量写入时默认带 `verifyAfterBatch` 回读验证（`verifyRanges` 可指定检查范围，`verifyAfterBatch: false` 关闭）
- `connector_suite_excel_format_range` — 字体、底色、边框、对齐、列宽、行高、数字格式、合并、冻结窗格、自动筛选（`merge` / `unmerge` 仍兼容，但不会做合并前校验；需要校验和回读请用独立合并工具）
- `connector_suite_excel_merge_cells` / `connector_suite_excel_unmerge_cells` / `connector_suite_excel_read_merged_cells` — 合并 / 取消合并 / 读合并区（A1 地址；返回行列边界为 1-based，`indexBase: 1`；需 ExcelApi 1.13）。合并前检查部分重叠（`MERGE_OVERLAP`）；合并多个非空单元格默认拒绝（`MERGE_WOULD_DISCARD_VALUES`），`allowDataLoss: true` 才丢弃并返回 `discardedCells`；`center: true` 合并后设水平居中并回读；去合并支持 `address`（可逗号分隔）、`mergedCells` 或 `all: true`，部分切穿报 `UNMERGE_PARTIAL_REGION`；使用 `getMergedAreasOrNullObject` 回读，旧宿主返回 `HOST_UNSUPPORTED`
- `connector_suite_excel_autofit_columns` / `connector_suite_excel_apply_report_table_preset` — 列宽与报表版式预设
- `connector_suite_excel_add_worksheet` / `connector_suite_excel_rename_worksheet` / `connector_suite_excel_delete_worksheet`
- `connector_suite_excel_insert_range` / `connector_suite_excel_delete_range` / `connector_suite_excel_clear_range`
- `connector_suite_excel_add_table` / `connector_suite_excel_format_table` / `connector_suite_excel_delete_table`
- `connector_suite_excel_set_data_validation` — 下拉框、输入限制
- `connector_suite_excel_add_comment` / `connector_suite_excel_add_image` / `connector_suite_excel_format_image` / `connector_suite_excel_delete_image`
- `connector_suite_excel_ensure_named_range_anchor` — 建一个稳定的命名区域，后续同步用名字而不是地址

**保存**：Excel 侧没有单独的保存工具，改动在用户窗口里实时生效。要落盘就告诉用户在 Excel 里按保存。

## Word（`connector_suite_word_*`）

**读**
- `connector_suite_word_read_document_identity` — 文档名、路径
- `connector_suite_word_read_document_structure` — 段落结构 + 基础格式；大文档用 `mode: "text"` 只取文本/角色，`mode: "structure"` 加样式元数据，`startIndex`/`endIndex` 分页，`fields` 限定格式字段（默认 `full` 全量较慢）
- `connector_suite_word_read_selection` — 当前选中的
- `connector_suite_word_read_tables` — 表格清单与单元格预览
- `connector_suite_word_read_table_style` — 某个表格的样式
- `connector_suite_word_find_text` — 定位
- `connector_suite_word_read_comments` / `connector_suite_word_read_revisions`

**写**
- `connector_suite_word_insert_text` — 在当前光标处插入
- `connector_suite_word_replace_text_tracked` — 单条查找替换，可开修订模式（`trackRevisions`）
- `connector_suite_word_replace_text_batch` — **一次调用做多处独立替换**：在同一个 Word.run 内集中查找、预检（无匹配/重复交叠/链式替换/`expectedCount` 不符直接拒绝且零写入）、一次排队写入并逐目标回读文本验证；每项 `{findText, replaceText, occurrence?, maxReplacements?, expectedCount?, matchCase?, matchWholeWord?}`，返回含 `verification` 与逐项结果
- `connector_suite_word_insert_table` / `connector_suite_word_replace_table_values` — 插表格 / 换内容
- `connector_suite_word_insert_image` / `connector_suite_word_format_image` / `connector_suite_word_delete_image`

**排版**
- `connector_suite_word_format_paragraphs` — 按段落索引、角色、样式、标题文字或包含文字定位后设格式
- `connector_suite_word_format_selection` / `connector_suite_word_apply_style` — 选区格式与样式
- `connector_suite_word_set_paragraph` — 段落对齐、缩进、行距、段前段后
- `connector_suite_word_apply_document_preset` / `connector_suite_word_format_news_article` — 整篇版式预设 / 中文新闻稿版式
- `connector_suite_word_format_table` / `connector_suite_word_format_tables` / `connector_suite_word_apply_table_settings` — 表格格式
- `connector_suite_word_merge_table_cells` / `connector_suite_word_unmerge_table_cells` / `connector_suite_word_read_merged_cells` — 合并 / 取消合并 / 读表格合并区（沿用 Word 的 0-based `tableIndex`/`rowIndex`/`columnIndex`，返回 `indexBase: 0`）。合并前检查越界与部分重叠（`MERGE_OVERLAP`），按 0-based 坐标读取 `beforeTexts`，合并后以 OOXML 回读并给出 `mergedText`、`missingTexts`、`contentPreserved`（原有非空文本缺失时 `verified: false`）；去合并支持当前 `tableIndex` 的 `startRow/startColumn/endRow/endColumn`、`mergedCells` 或 `all: true`，切穿已有合并区报错，返回 `verified` / `unmerged` / `results` / `remainingMergedCells`；读结果带 `complete` / `partial` / `partialCount` / `partialMergedCells` / `truncated`。表格定位可用 `tableIndex`（0-based）或 `target: "First"`/`"Selection"`
- `connector_suite_word_copy_table_style` / `connector_suite_word_capture_table_format` / `connector_suite_word_save_table_format_template` / `connector_suite_word_apply_table_format_template`

**批注**：`connector_suite_word_add_comment` / `connector_suite_word_add_comment_to_range` / `connector_suite_word_read_comments`

## Word 替换定位、备份与恢复

- 整表替换、跨节替换或其他结构性写入前，先说明保存及备份会落盘并取得用户明确同意；Word 没有本插件的保存工具，请用户在 Word 中保存。核对 `connector_suite_word_read_document_identity` 的身份和本地路径，将已保存文件复制到同目录 `_历史版本备份/`，使用不覆盖已有文件的时间戳文件名，并验证备份可读且对应当前保存版本。未保存、无本地路径或备份失败时停止写入，不要编造保存工具。
- 文本替换前用 `connector_suite_word_find_text` 检查全文匹配及上下文；结果不完整或多处匹配时，扩大查找文本直到唯一，不能唯一定位就停止。对 `connector_suite_word_format_paragraphs` 的标题、包含文本及索引定位也要先用 `connector_suite_word_read_document_structure` 核对目标和相邻段落；段落索引变动后重新读取。用户明确要求批量替换时，逐项确认范围及预期数量，不因设置 `maxReplacements` 就假定目标正确。
- 每批替换后用 `connector_suite_word_read_document_structure` 回读并核对受影响范围的标题、相邻内容及字数；大文档用 `mode`/`startIndex`/`endIndex` 分页读取，若长度限制或宿主能力使范围无法完整覆盖，停止后续操作并如实报告，不得声称验证通过。多处独立替换优先用 `connector_suite_word_replace_text_batch`，并检查返回的 `verification`。异常立即停止并报告。定位 `_历史版本备份/` 中最近且已验证的备份；恢复前说明覆盖影响并取得用户明确授权，确认目标关闭，恢复后重新打开绑定并回读。文件级修复仅在用户明确授权时使用，不能保证备份必然恢复成功。

## 已知的坑

- **Word 文档工具按段落索引定位**：先用 `connector_suite_word_read_document_structure` 拿到索引，再按索引改，别靠猜。
- **Excel 没有保存工具**：Excel 侧的 34 个工具里没有任何一个是保存，改动在用户窗口里实时生效。不要去编一个保存工具的名字。
- **列宽单位**：`connector_suite_excel_format_range` 的 `columnWidthUnit` 选 `auto` 让它按宿主判断，`officeJs` 和 `excelUi` 数值不一样。
- **写入前先确认区域是不是空的**：`connector_suite_excel_read_used_range` 看一下，别把用户原有数据盖掉。
