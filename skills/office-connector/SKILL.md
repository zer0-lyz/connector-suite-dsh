---
name: office-connector
description: |
  只操作微软 Excel 和 Word（不碰 WPS）。当用户明确说 Excel、Word、Office，或者打开的文档 host 是 office 时用。
  触发条件：用户说"Excel 里""Word 文档""这个 xlsx""这个 docx"，或 `connector_suite_list_documents` 返回的 `host` 是 `office`。
  Office 和 WPS 的工具族完全不通（`excel_*`/`word_*` 对 `et_*`/`wpp_*`），用错族工具会直接失败。
---

# Office 连接器：Excel 与 Word

## 和 WPS 的区别

| | Office | WPS |
|---|---|---|
| 表格工具族 | `excel_*` | `et_*` |
| 文字工具族 | `word_*` | `wpp_*` |
| 后台地址 | 127.0.0.1:40115 | 127.0.0.1:40215 |

**两套工具参数不一样、名字不一样，不能互换。**

## 标准顺序

1. 调 `connector_suite_list_documents`，找出 `host` 是 `office` 的文档。
2. 没绑到本对话就调 `connector_suite_bind_document`（带 `sessionId`）。
3. 用 `excel_*` / `word_*` 工具读写；绑了多个文档时每个调用都带 `sessionId`。
4. 写完回读核对。

环境问题先调 `connector_suite_status`，看 Office 那条线是绿是红。

## Excel（`excel_*`）

**读**
- `excel_list_worksheets` — 有哪些工作表
- `excel_read_range` — 读指定区域
- `excel_read_selection` — 读用户当前选中的
- `excel_read_used_range` — 读整张表的已用区域（不知道数据范围在哪时用它）
- `excel_read_named_range` — 按命名区域读
- `excel_find_cells` — 按内容找
- `excel_list_tables` / `excel_list_comments` / `excel_get_column_widths` / `excel_get_data_validation`

**写**
- `excel_write_range` — 写值 / 公式 / 数字格式
- `excel_write_blocks` — **一次调用写多块**，每块可带格式、公式、批注、数据验证。改多处用它
- `excel_format_range` — 字体、底色、边框、对齐、列宽、行高、数字格式、合并、冻结窗格、自动筛选
- `excel_autofit_columns` / `excel_apply_report_table_preset` — 列宽与报表版式预设
- `excel_add_worksheet` / `excel_rename_worksheet` / `excel_delete_worksheet`
- `excel_insert_range` / `excel_delete_range` / `excel_clear_range`
- `excel_add_table` / `excel_format_table` / `excel_delete_table`
- `excel_set_data_validation` — 下拉框、输入限制
- `excel_add_comment` / `excel_add_image` / `excel_format_image` / `excel_delete_image`
- `excel_ensure_named_range_anchor` — 建一个稳定的命名区域，后续同步用名字而不是地址

**保存**：Excel 侧没有单独的保存工具，改动在用户窗口里实时生效。要落盘就告诉用户在 Excel 里按保存。

## Word（`word_*`）

**读**
- `word_read_document_identity` — 文档名、路径
- `word_read_document_structure` — 段落结构 + 基础格式
- `word_read_selection` — 当前选中的
- `word_read_tables` — 表格清单与单元格预览
- `word_read_table_style` — 某个表格的样式
- `word_find_text` — 定位
- `word_read_comments` / `word_read_revisions`

**写**
- `word_insert_text` — 在当前光标处插入
- `word_replace_text_tracked` — 查找替换，可开修订模式（`trackRevisions`）
- `word_insert_table` / `word_replace_table_values` — 插表格 / 换内容
- `word_insert_image` / `word_format_image` / `word_delete_image`

**排版**
- `word_format_paragraphs` — 按段落索引、角色、样式、标题文字或包含文字定位后设格式
- `word_format_selection` / `word_apply_style` — 选区格式与样式
- `word_set_paragraph` — 段落对齐、缩进、行距、段前段后
- `word_apply_document_preset` / `word_format_news_article` — 整篇版式预设 / 中文新闻稿版式
- `word_format_table` / `word_format_tables` / `word_apply_table_settings` — 表格格式
- `word_copy_table_style` / `word_capture_table_format` / `word_save_table_format_template` / `word_apply_table_format_template`

**批注**：`word_add_comment` / `word_add_comment_to_range` / `word_read_comments`

## 已知的坑

- **Word 文档工具按段落索引定位**：先用 `word_read_document_structure` 拿到索引，再按索引改，别靠猜。
- **Excel 没有保存工具**：Excel 侧的 31 个工具里没有任何一个是保存，改动在用户窗口里实时生效。不要去编一个保存工具的名字。
- **列宽单位**：`excel_format_range` 的 `columnWidthUnit` 选 `auto` 让它按宿主判断，`officeJs` 和 `excelUi` 数值不一样。
- **写入前先确认区域是不是空的**：`excel_read_used_range` 看一下，别把用户原有数据盖掉。
