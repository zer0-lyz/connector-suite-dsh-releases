---
name: connector-suite-dsh-wps
description: |
  只操作 WPS 表格和 WPS 文字（不碰 Excel / Word）。当用户明确说 WPS、或者打开的文档 host 是 wps 时用。
  触发条件：用户说"WPS 表格""WPS 文字""WPS 里这个表""WPS 文档排版"，或 `connector_suite_list_documents` 返回的 `host` 是 `wps`。
  WPS 和 Office 的工具族完全不通（`connector_suite_et_*`/`connector_suite_wpp_*` 对 `connector_suite_excel_*`/`connector_suite_word_*`），用错族工具会直接失败。
---

# WPS 连接器：WPS 表格与 WPS 文字

**本插件的独立工具名**：本文下方所有工具示例都已写成完整名字（`connector_suite_et_read_range` 这种）。无前缀的旧简写（`et_read_range` 等）默认**不注册**，照旧名调用会找不到工具；只有管理员在插件配置里显式打开 `registerLegacyAliases` 才有。只操作用户明确指定且已绑定本对话的文档，未经明确授权不得自动绑定。配置仅在用户明确要求时调用 `connector_suite_wps_setup`。

## 总则与文档已关闭时

本 skill 被调用后，文档读写一律优先使用 `connector_suite_et_*` / `connector_suite_wpp_*`；改用 python-docx、openpyxl 等文件级脚本仅在用户明确要求时允许，须先说明风险并获得确认，不得静默降级。

`connector_suite_wpp_*` 只能操作已打开且绑定的文档。调用 `connector_suite_list_documents`：目标已打开但未绑定时，仅在用户明确授权后调用 `connector_suite_bind_document`；文档已关闭或会话失效时停止操作，提示用户在 WPS 中重新打开，再经明确授权绑定。重新核对文档身份和 `sessionId`；禁止静默改用文件级处理。

## 和 Office 的区别

| | WPS | Office |
|---|---|---|
| 表格工具族 | `connector_suite_et_*` | `connector_suite_excel_*` |
| 文字工具族 | `connector_suite_wpp_*` | `connector_suite_word_*` |
| 本插件后台地址 | 127.0.0.1:40260 | localhost:40261 |

**两套工具参数不一样、名字不一样，不能互换。** 拿着 `connector_suite_excel_read_range` 去读 WPS 表格一定失败。

## 标准顺序

0. **用户已经在面板里点过「绑定」的文档不用再绑**，直接从第 3 步开始。拿不准时先调一次 `connector_suite_list_documents`，看 `boundToThisThread`。
1. 调 `connector_suite_list_documents`，找出 `host` 是 `wps` 的文档。
2. 尚未绑定时，仅在用户明确授权绑定该文档后调用 `connector_suite_bind_document`（带 `sessionId`）；否则不要绑定或读写。
3. 用 `connector_suite_et_*` / `connector_suite_wpp_*` 工具读写；绑了多个文档时每个调用都带 `sessionId`。
4. 写完回读核对。

环境问题先调 `connector_suite_status`，看 WPS 那条线是绿是红。

## WPS 表格（`connector_suite_et_*`）

**读**
- `connector_suite_et_list_worksheets` — 有哪些工作表
- `connector_suite_et_read_range` — 读指定区域（`address` 如 `A1:D20`，`sheetName`）
- `connector_suite_et_read_used_range` — 不知道数据范围时直接读整张表的已用区域（返回 `usedRange` 地址与行列范围）
- `connector_suite_et_read_selection` — 读用户当前选中的
- `connector_suite_et_read_format_sample` — 读指定单元格的格式
- `connector_suite_et_find_cells` — 按内容找单元格
- `connector_suite_et_verify_range` — 检查区域有没有公式错误
- `connector_suite_et_inspect_sheet_overlays` — 看浮动形状、批注、数据验证

**写**
- `connector_suite_et_write_range` — 写值 / 公式 / 数字格式（`formulaRanges` 单独给公式）
- `connector_suite_et_write_blocks` — **一次调用写多块**，每块可带自己的格式。改多处用它，别循环调 write_range；单次同步批量写入时默认带 `verifyAfterBatch` 回读验证（`verifyRanges` 可指定范围，`verifyAfterBatch: false` 关闭）
- `connector_suite_et_format_range` — 字体、底色、边框、对齐、列宽、行高、数字格式
- `connector_suite_et_merge_cells` / `connector_suite_et_unmerge_cells` / `connector_suite_et_read_merged_cells` — 合并 / 取消合并 / 读合并区。`address` 为 1-based 矩阵地址；合并前检查部分重叠（`MERGE_OVERLAP`），保留左上角值并列 `droppedCells`；`center: true` 合并后设水平居中并回读；去合并切穿已有合并区返回 `UNMERGE_PARTIAL_REGION`；合并后以 `MergeArea` 回读，读结果带 `complete` 以及 `partial` / `partialCount` / `partialMergedCells` 标记
- `connector_suite_et_format_range_batch` — **一次调用批量格式**（`items: [{address, bold, fillColor, numberFormat, ...}]`，每项字段与 `et_format_range` 相同、均为扁平字段）；整批先预检（未知字段 / 非法地址 / 工作表不存在则 0 项应用）。排版一整张表（标题 / 表头 / 数据区 / 列宽）用它，别连发多条 `et_format_range`。
- `connector_suite_et_insert_range` / `connector_suite_et_delete_range` — 插删单元格并位移
- `connector_suite_et_add_worksheet` / `connector_suite_et_rename_worksheet` / `connector_suite_et_delete_worksheet`
- `connector_suite_et_clear_range` — 清内容 / 清格式 / 全清
- `connector_suite_et_create_chart` / `connector_suite_et_insert_picture` / `connector_suite_et_insert_shape`

**保存**：`connector_suite_et_save_workbook`。只有用户要求才存。

## WPS 文字（`connector_suite_wpp_*`）

**读**
- `connector_suite_wpp_read_document_identity` — 文档名、路径
- `connector_suite_wpp_read_document_text` — 正文全文（可给 `start`/`end`）
- `connector_suite_wpp_read_selection` — 当前选中的内容
- `connector_suite_wpp_list_paragraphs` — 段落清单，带序号和格式摘要（**按段落号操作前必须先调它**）；用 `fields` 只取需要的字段（如 `["index","text"]`）或 `lightweight: true` 避免整篇扫描与格式读取
- `connector_suite_wpp_list_tables` / `connector_suite_wpp_read_table` / `connector_suite_wpp_read_table_cell` — 表格结构与内容
- `connector_suite_wpp_find_text` / `connector_suite_wpp_find_block` — 定位
- `connector_suite_wpp_read_format` / `connector_suite_wpp_read_paragraph_format` / `connector_suite_wpp_read_text_format` / `connector_suite_wpp_read_table_format` — 读格式

**写**
- `connector_suite_wpp_insert_text` — 在当前光标处插入
- `connector_suite_wpp_insert_after_paragraph` / `connector_suite_wpp_insert_before_paragraph` — 按段落号插入（比算字符偏移稳）
- `connector_suite_wpp_replace_paragraph` / `connector_suite_wpp_replace_block` / `connector_suite_wpp_replace_between_anchors` — 替换
- `connector_suite_wpp_replace_text_batch` — **一次调用做多处独立替换**：全文只扫一遍、预检（无命中/重复交叠/链式替换直接拒绝且零写入）、一次排队写入并按区间回读核对；每项 `{findText, replaceText, index?, occurrence?, ...}`，返回含逐项验证结果
- `connector_suite_wpp_insert_table` / `connector_suite_wpp_insert_table_with_layout` / `connector_suite_wpp_insert_table_after_paragraph` — 插表格
- `connector_suite_wpp_write_table_cell` / `connector_suite_wpp_replace_table_values` — 写表格内容
- `connector_suite_wpp_insert_table_rows` / `connector_suite_wpp_insert_table_columns` / `connector_suite_wpp_delete_table_rows` / `connector_suite_wpp_delete_table_columns`
- `connector_suite_wpp_merge_table_cells` — 合并单个连续矩形区域（`tableIndex`、`startRow`、`startColumn`、`endRow`、`endColumn` 均为 1-based，返回 `indexBase: 1`）。合并前检查越界与部分重叠（`MERGE_OVERLAP`），按 1-based 坐标读取 `beforeTexts`，合并后以 OOXML 回读并给出 `mergedText`、`missingTexts`、`contentPreserved`（原有非空文本缺失时 `verified: false`）
- `connector_suite_wpp_apply_merged_cells` — 批量应用 `mergedCells: [{tableIndex,startRow,startColumn,endRow,endColumn}]`（旧接口，保留）
- `connector_suite_wpp_unmerge_table_cells` — 取消单区域合并（`tableIndex` + 四个坐标）或 `all: true` 取消整表全部合并；切穿已有合并区报错且不改动，返回 `verified` / `unmerged` / `results` / `remainingMergedCells`
- `connector_suite_wpp_read_merged_cells` — 读取指定表的合并区域，返回 `mergedCells`（每项含 `startRow`/`startColumn`/`endRow`/`endColumn`/`rowSpan`/`columnSpan`，1-based）、`complete`、`partial` / `partialCount` / `partialMergedCells` 与 `truncated`
- `connector_suite_wpp_insert_news_article` — 插入一篇排好版的文章（标题 + 副标题 + 正文 + 来源注）
- `connector_suite_wpp_insert_image` / `connector_suite_wpp_insert_page_break`

**排版**
- `connector_suite_wpp_apply_paragraph_format_by_indexes` — 按段落号批量设对齐、缩进、行距、段前段后
- `connector_suite_wpp_apply_text_format` / `connector_suite_wpp_format_selection` — 字体、字号、加粗、颜色
- `connector_suite_wpp_apply_style` / `connector_suite_wpp_list_styles` — 套样式
- `connector_suite_wpp_copy_paragraph_format` / `connector_suite_wpp_copy_selected_paragraph_format_to_indexes` — 把一个段落的格式刷给一批段落
- `connector_suite_wpp_format_table` / `connector_suite_wpp_format_table_range` / `connector_suite_wpp_format_table_rows` / `connector_suite_wpp_format_table_columns` / `connector_suite_wpp_apply_cell_format`
- `connector_suite_wpp_set_column_widths` / `connector_suite_wpp_set_row_heights` / `connector_suite_wpp_reset_table_layout`
- `connector_suite_wpp_save_table_format_template` / `connector_suite_wpp_apply_table_format_template` — 表格格式存成模板复用

**批注与修订**
- `connector_suite_wpp_add_comment` / `connector_suite_wpp_add_comment_by_text` / `connector_suite_wpp_add_comments_batch` / `connector_suite_wpp_read_comments` / `connector_suite_wpp_delete_comment`
- `connector_suite_wpp_set_track_changes` 开关；`connector_suite_wpp_read_revisions` / `connector_suite_wpp_accept_revision` / `connector_suite_wpp_reject_revision` / `connector_suite_wpp_accept_all_revisions` / `connector_suite_wpp_reject_all_revisions`

**保存**：`connector_suite_wpp_save_document`。只有用户要求才存。

## 替换前定位、备份与恢复

- 结构性写操作（整表替换、跨节替换、删行列）前，说明保存及备份会落盘并取得用户明确同意；确认文档身份和可用路径，调用 `connector_suite_wpp_save_document` 保存，再将磁盘文件复制到同目录 `_历史版本备份/`，使用不覆盖已有文件的时间戳文件名，验证备份存在且可读。此备份只复制文件，不得用文件级脚本编辑文档。未保存、无本地路径、备份失败或不能确认备份对应当前内容时停止写入，说明原因。
- 调用 `connector_suite_wpp_replace_between_anchors`、`connector_suite_wpp_replace_block` 前，用 `connector_suite_wpp_find_text` 在全文分别查找起始/结束锚点或块锚点；确认结果完整且各自唯一、顺序正确，并回读目标段落和相邻标题。若重复，扩长锚文本并重新查找直到唯一；无法证明唯一或结果被截断时停止。不要用首次匹配猜测目标。
- 优先用 `connector_suite_wpp_list_paragraphs` 取得最新段落号及上下文，再用 `connector_suite_wpp_insert_after_paragraph`、`connector_suite_wpp_apply_paragraph_format_by_indexes` 或 `connector_suite_wpp_replace_paragraph`；替换前核对目标段落文本与相邻标题，段落号可能因编辑变化，批量操作中须重新定位。段落替换无需虚构起止锚点，但不得依赖未核实索引。
- 每批替换后用 `connector_suite_wpp_read_document_text` / `connector_suite_wpp_list_paragraphs` 回读覆盖完整影响范围，比较节标题、相邻内容及字数与预期；异常立即停止、保留现场并向用户报告。定位 `_历史版本备份/` 中最近且已验证的备份；恢复会覆盖数据，须先说明影响、取得用户明确授权并确认目标文档已关闭，安全恢复后重新打开绑定并核对。文件级修复仅限用户明确授权，不能把备份当成保证恢复成功。

## 已知的坑

- **表格列数不一致**：`connector_suite_wpp_replace_table_values` 报“目标 WPS 文字表格列数与源数据列数不一致”时停止重试；先读取表格并核对行列映射、合并单元格及目标范围，在确认可逐格写入且不需变更结构后，使用 `connector_suite_wpp_write_table_cell`（`preserveStyle: true`）逐格写，再用 `connector_suite_wpp_read_table` 回读校验。映射不明确或宿主不支持时停止并说明。
- **WPS 文字的字符偏移不稳定**：能按段落号（`*_by_indexes` / `*_after_paragraph`）就别用 start/end 偏移。
- **批量改段落格式**：一次 `connector_suite_wpp_apply_paragraph_format_by_indexes` 传一组段落号，不要一个一个调。
- **表格格式复制**：`connector_suite_wpp_copy_table_style` 默认不复制列宽行高合并单元格，要一起复制就显式给 `scope`。
- **WPS Mac 版功能比 Windows 少**：个别工具在 Mac 上会返回宿主不支持，这时如实告诉用户，不要重试同一个工具。
