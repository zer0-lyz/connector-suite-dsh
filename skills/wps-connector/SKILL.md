---
name: wps-connector
description: |
  只操作 WPS 表格和 WPS 文字（不碰 Excel / Word）。当用户明确说 WPS、或者打开的文档 host 是 wps 时用。
  触发条件：用户说"WPS 表格""WPS 文字""WPS 里这个表""WPS 文档排版"，或 `connector_suite_list_documents` 返回的 `host` 是 `wps`。
  WPS 和 Office 的工具族完全不通（`et_*`/`wpp_*` 对 `excel_*`/`word_*`），用错族工具会直接失败。
---

# WPS 连接器：WPS 表格与 WPS 文字

## 和 Office 的区别

| | WPS | Office |
|---|---|---|
| 表格工具族 | `et_*` | `excel_*` |
| 文字工具族 | `wpp_*` | `word_*` |
| 后台地址 | 127.0.0.1:40215 | 127.0.0.1:40115 |

**两套工具参数不一样、名字不一样，不能互换。** 拿着 `excel_read_range` 去读 WPS 表格一定失败。

## 标准顺序

1. 调 `connector_suite_list_documents`，找出 `host` 是 `wps` 的文档。
2. 没绑到本对话就调 `connector_suite_bind_document`（带 `sessionId`）。
3. 用 `et_*` / `wpp_*` 工具读写；绑了多个文档时每个调用都带 `sessionId`。
4. 写完回读核对。

环境问题先调 `connector_suite_status`，看 WPS 那条线是绿是红。

## WPS 表格（`et_*`）

**读**
- `et_list_worksheets` — 有哪些工作表
- `et_read_range` — 读指定区域（`address` 如 `A1:D20`，`sheetName`）
- `et_read_selection` — 读用户当前选中的
- `et_read_format_sample` — 读指定单元格的格式
- `et_find_cells` — 按内容找单元格
- `et_verify_range` — 检查区域有没有公式错误
- `et_inspect_sheet_overlays` — 看浮动形状、批注、数据验证

**写**
- `et_write_range` — 写值 / 公式 / 数字格式（`formulaRanges` 单独给公式）
- `et_write_blocks` — **一次调用写多块**，每块可带自己的格式。改多处用它，别循环调 write_range
- `et_format_range` — 字体、底色、边框、对齐、列宽、行高、数字格式
- `et_insert_range` / `et_delete_range` — 插删单元格并位移
- `et_add_worksheet` / `et_rename_worksheet` / `et_delete_worksheet`
- `et_clear_range` — 清内容 / 清格式 / 全清
- `et_create_chart` / `et_insert_picture` / `et_insert_shape`

**保存**：`et_save_workbook`。只有用户要求才存。

## WPS 文字（`wpp_*`）

**读**
- `wpp_read_document_identity` — 文档名、路径
- `wpp_read_document_text` — 正文全文（可给 `start`/`end`）
- `wpp_read_selection` — 当前选中的内容
- `wpp_list_paragraphs` — 段落清单，带序号和格式摘要（**按段落号操作前必须先调它**）
- `wpp_list_tables` / `wpp_read_table` / `wpp_read_table_cell` — 表格结构与内容
- `wpp_find_text` / `wpp_find_block` — 定位
- `wpp_read_format` / `wpp_read_paragraph_format` / `wpp_read_text_format` / `wpp_read_table_format` — 读格式

**写**
- `wpp_insert_text` — 在当前光标处插入
- `wpp_insert_after_paragraph` / `wpp_insert_before_paragraph` — 按段落号插入（比算字符偏移稳）
- `wpp_replace_paragraph` / `wpp_replace_block` / `wpp_replace_between_anchors` — 替换
- `wpp_insert_table` / `wpp_insert_table_with_layout` / `wpp_insert_table_after_paragraph` — 插表格
- `wpp_write_table_cell` / `wpp_replace_table_values` — 写表格内容
- `wpp_insert_table_rows` / `wpp_insert_table_columns` / `wpp_delete_table_rows` / `wpp_delete_table_columns`
- `wpp_merge_table_cells` / `wpp_apply_merged_cells`
- `wpp_insert_news_article` — 插入一篇排好版的文章（标题 + 副标题 + 正文 + 来源注）
- `wpp_insert_image` / `wpp_insert_page_break`

**排版**
- `wpp_apply_paragraph_format_by_indexes` — 按段落号批量设对齐、缩进、行距、段前段后
- `wpp_apply_text_format` / `wpp_format_selection` — 字体、字号、加粗、颜色
- `wpp_apply_style` / `wpp_list_styles` — 套样式
- `wpp_copy_paragraph_format` / `wpp_copy_selected_paragraph_format_to_indexes` — 把一个段落的格式刷给一批段落
- `wpp_format_table` / `wpp_format_table_range` / `wpp_format_table_rows` / `wpp_format_table_columns` / `wpp_apply_cell_format`
- `wpp_set_column_widths` / `wpp_set_row_heights` / `wpp_reset_table_layout`
- `wpp_save_table_format_template` / `wpp_apply_table_format_template` — 表格格式存成模板复用

**批注与修订**
- `wpp_add_comment` / `wpp_add_comment_by_text` / `wpp_add_comments_batch` / `wpp_read_comments` / `wpp_delete_comment`
- `wpp_set_track_changes` 开关；`wpp_read_revisions` / `wpp_accept_revision` / `wpp_reject_revision` / `wpp_accept_all_revisions` / `wpp_reject_all_revisions`

**保存**：`wpp_save_document`。只有用户要求才存。

## 已知的坑

- **WPS 文字的字符偏移不稳定**：能按段落号（`*_by_indexes` / `*_after_paragraph`）就别用 start/end 偏移。
- **批量改段落格式**：一次 `wpp_apply_paragraph_format_by_indexes` 传一组段落号，不要一个一个调。
- **表格格式复制**：`wpp_copy_table_style` 默认不复制列宽行高合并单元格，要一起复制就显式给 `scope`。
- **WPS Mac 版功能比 Windows 少**：个别工具在 Mac 上会返回宿主不支持，这时如实告诉用户，不要重试同一个工具。
