---
name: connector-suite-dsh-wps
description: |
  只操作 WPS 表格和 WPS 文字（不碰 Excel / Word）。当用户明确说 WPS、或者打开的文档 host 是 et 或 wpp 时用。
  触发条件：用户说"WPS 表格""WPS 文字""WPS 里这个表""WPS 文档排版"，或 `connector_suite_list_documents` 返回的 `host` 是 `et` 或 `wpp`。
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

## 最短执行规程（本段优先于下文工具目录）

**执行所有权（必须遵守）**：允许委派给子代理，但同一文档、同一目标范围的一次写入只能有一个明确执行者；父代理与子代理不得同时写同一目标或重复发出相同计划。可并行处理明确不重叠的独立文档/范围，读取也须避免重复。子代理返回准确宿主、目标、状态、核验回执及剩余范围；父代理必须接受完整成功回执、直接交付，不自行重复写入或回读，除非发现具体失败、核验缺口或独立业务断言。未知或超时先对账，不得重放。

**完整表格首选**：一次 `write_blocks`（完整安全 tablePlanJson 缺省 incremental；推荐显式）传 `tablePlanJson` 字符串，不同时传 blocks。例如 JSON：`{"sheetName":"Sheet1","start":"A1","headers":["日期","单价","数量","金额"],"rows":[["2027-01-01",2,3,null]],"columns":[{"format":{"numberFormat":"yyyy-mm-dd"}},{"format":{"numberFormat":"0.00"}},{},{"formulaTemplate":"=B{row}*C{row}","format":{"numberFormat":"0.00"}}]}`。每列一个 columns 对象；公式列用 null 占位；可加 title/titleFormat/headerFormat/extraBlocks；复杂独立区域才使用 blocks。数字格式 null 表示保留，颜色用 #RRGGBB，尺寸直接数字，不传无关字段。WPS ET 的通用 fontName 只有原生 Font.Name 可读才可写；PLAN_FONT_NAME_UNSUPPORTED 表示预检零写。若字体非用户必要要求，可说明并明确省略该字段后提交修正版；如指定字体是必要条件，则停下说明，不静默降级。预检失败一次修正全部列出的错误，明确零写方可重提；成功停止。WPS 轴尺寸专用批量核验，按已核验轴和保留剩余计划处理；paused 明确未写下一块时仅重新提交未完成独立块，若有未核验公式或 unknown 则先对账而非盲重写。WPS 读取错误扫描 partial/skipped 时，formulaErrorCount 仅是下限，必须明确未扫描格数；只有确有全区错误核验要求才按更小范围补扫，不重复无关回读。Word / WPS Writer 独立段落追加使用 `insertLocation:"DocumentEnd", paragraphsJson:"[\"段落一\",\"段落二\"]", executionMode:"incremental"`，不要用字面反斜杠 r/n；原段落顺序必须保留；只核对段落次序/文本时明确 fields:[index,text]、includeContainer:false，只有需要版面容器时才读取容器。WPS Writer 段落只读可用 lightweight:true, fields:[index,text]；coverage.complete 与 remaining/unreadable 明确是否读全。WPS Writer 有界分批返回 paused 时，只根据明确已核验和剩余 expectedCount 对账后继续剩余项；超时未知严禁盲重放。

1. **识别目标**：已知当前会话已绑定、host、sessionId 且 `capabilities.incrementalReady=true`，不重复列文档；否则先调一次 `connector_suite_list_documents`，以实际 `host`（`et/wpp/excel/word`）、`documentName`、`sessionId`、`boundToThisThread` 与 `capabilities` 为准。多个候选且用户未指明则问；不存在则请打开，停止。只在明确授权时绑定；不得查看源码/文件系统、安装包、日志猜版本或换宿主。
2. **定位与计划**：业务目标不明确时，仅进行必要的定向读取；用户指定完整明确范围时不额外读整文档。非空内容覆盖必须核对目标并有用户授权，逐块 `overwriteConfirmed:true`；不设置顶层覆盖。确认 host 路由（`et` WPS 表格、`wpp` WPS 文字、`excel` Excel、`word` Word）；每次使用准确 sessionId。能力回执为 `reload_required` 或 `channel_not_ready` 时停止并提示刷新/等待当前加载项就绪，不能降级或绕开。
3. **单次提交**：表格优先 `connector_suite_et_write_blocks` / `connector_suite_excel_write_blocks` + `executionMode:"incremental"`。每块指定 sheetName、局部 A1 及精确二维 `values/formulas/numberFormats`；可用 JSON 字符串矩阵（`valuesJson` 等，互斥）；公式严禁在 values/valuesJson 中传入并要求推断，incremental 遇到 true 与 = 字符串会零写拒绝；明确 formulas/formulasJson，或连续公式可用 `formulaTemplate:"=A{row}*B{row}"`，绝对 A1 行列占位 `{row}/{col}`，或明确 `formulaRanges`（完整包含于主块或独立且不交叠）。默认 ISO 字符串按文本；需原生日期指定相应格 `yyyy-mm-dd`，文本指定 `@`。统一数字格式用 `format.numberFormat`；独立矩形一次发送，由宿主分块预检、写数据、写公式、格式、核验、重算检查。大块不要逐格调用。不支持的结构性操作使用经授权的专用工具，非增量模式不可声明增量成功。默认空 Sheet1 仅在用户明确授权删除时使用 WPS ET delete_worksheet，参数 sheetName:Sheet1、confirmBlank:true（不传 force）；原生严格证明空白、对象/引用/合并均无问题才执行，否则停止，不绕开。网格线显示用 et.set_gridlines 或 excel.set_gridlines，参数明确 sheetName 与 showGridlines:true/false，真实视图状态回读；不是单元格边框，不借助清除格式；WPS 若不能定位指定视图则仅允许实际活动表，不自动切换。工作表隐藏/恢复用 et.set_worksheet_visibility 或 excel.set_worksheet_visibility（明确 sheetName 与 visible:true/false），只改普通工作表状态，最后可见、VeryHidden、系统表拒绝，成功回执即停。链接图表优先 et/excel.create_chart_verified（明确 sheetName、name、title、chartType、sourceRange 为首行标题首列类别的本地矩形、anchor为源外单元格；真实源引用核验），list_charts_verified 读回实际图表，禁止外部链接；若可能已插入则不要重放。文字精确替换用 `connector_suite_wpp_replace_text_batch` / `connector_suite_word_replace_text_batch` + `executionMode:"incremental"`；每项明确原词、新词、预期数量，1–20 处独立目标，不能重叠/链式；插入用对应 `insert_text` 的增量模式，非空选区必须精确 `expectedSelection`。严禁关闭核验/失败继续。
4. **成功即停止**：增量返回 `status:"completed"` AND `blocksOk:true` AND `verification.ok:true`，无未完成范围和警告，写入、公式结果及支持格式已由宿主核验。直接结束，不再读回相同内容、不检查源码版本。若用户目标包括额外业务合计或布局，可只核对该业务断言。其他确无完整回执的旧工具才需要针对性回读。预检失败明确零写；中途失败按 `remaining/failure` 仅核验失败范围，不重放已验证块；未知或迟到回执先对账，不能重复插入。响应需明确部分完成与未执行。仅用户要求时保存。设置/安装仅用户明确要求，不自动执行。

## WPS 表格（`connector_suite_et_*`）

**读**
- `connector_suite_et_list_worksheets` — 有哪些工作表
- `connector_suite_et_read_range` — 读指定区域（`address` 如 `A1:D20`，`sheetName`）
- `connector_suite_et_read_used_range` — 不知道数据范围时直接读整张表的已用区域（返回 `usedRange` 地址与行列范围）
- `connector_suite_et_read_selection` — 读用户当前选中的
- `connector_suite_et_read_format_sample` — 读指定单元格的格式
- `connector_suite_et_find_cells` — 按内容找单元格
- `connector_suite_et_verify_range` — 检查区域有没有公式错误；只有 `formulaErrorScan.complete: true` 且无错误才算通过。批量 Text 不可用时扫描有时间预算，partial/skipped 或 remaining > 0 必须缩小区域复查；普通读取值不代表公式扫描完整。
- `connector_suite_et_inspect_sheet_overlays` — 看浮动形状、批注、数据验证

**写**
- `connector_suite_et_write_range` — 写值 / 公式 / 数字格式（`formulaRanges` 单独给公式）
- `connector_suite_et_write_blocks` — **一次调用写多块**，每块可带自己的格式。改多处用它，别循环调 write_range；增量模式按上方规程，完整核验成功即可停止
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

## 大文档性能
- 只做目录/定位：WPS 文字 `list_tables {includeValues:false}`、Word `read_tables {metadataOnly:true}`；逐表使用分页。WPS 段落仅文本时显式 `fields:["index","text"]`；需核对表内归属和格式则请求相应完整信息。
- Excel 值读取默认主动传 `fields:["values"]`；需要公式/显示文本/数字格式时显式增加字段。WPS/Excel 大表先 `metadataOnly:true` 获取边界，再按明确 A1 地址分块（单次最多 100000 格，复杂文本宜更小）。查找指定地址，避免扫描不相关 UsedRange。收到 READ_RESULT_TOO_LARGE 等错误应缩小范围，而非重放写命令。
- 连续写入使用既有批量工具，保留目标文档身份、覆盖确认、公式/格式和写后校验；性能选项仅用于读取，不得降低核验标准。

DSH 对话侧优先使用 `valuesJson`、`formulasJson` 或 `numberFormatsJson` 传送精确二维矩阵的 JSON 字符串（如 `formulasJson: "[[\"=1/0\"]]" `）；同字段的数组和 JSON 字符串不得同时传。空矩阵或空行会在下发前拒绝，避免上游丢失内层元素却误报成功。验算预期可使用 `expectedValuesJson` / `expectedFormulasJson`。

### 精确文档段落排版与显式导航
仅对明确正文段落排版，用 wpp.format_paragraphs_verified / word.format_paragraphs_verified，targets 每条完整 index、expectedText，WPP从1、Word从0；format 仅 fontSize、bold、alignment（left/center/right/justify）、spaceBefore、spaceAfter。不可使用选区、文本替换或宽泛样式，所有目标与格式能力前置确认，原文及既有表结构/内容核验，成功停止。需要让用户看到指定工作表时，才显式调用 et.select_range/excel.select_range，sheetName+本地A1+verifySelection:true；后台批量不激活工作表。

### 精确文档表格
仅明确文末新建表格时使用 wpp.insert_table_verified / word.insert_table_verified，location:DocumentEnd、矩形 values/valuesJson（最多200单元格），不使用选区；核验实际全部单元格、原正文/旧表及插入位置。对于已读回指定表的基本格式，用 wpp.format_table_verified（tableIndex从1）/word.format_table_verified（从0），完整 expectedValues/expectedValuesJson 和 format 仅 headerBold/fontSize/cellAlignment。真实原生字段回读，原文本/其它表证明不变；任何不可读或错位不自动重放。不要调用未核验的宽泛表格格式、删表或替换数据。

### 已授权图片素材
只对用户明确提供的PNG/JPEG字节调用 wpp.insert_image_verified / word.insert_image_verified（location:DocumentEnd、imageBase64，≤2MB；不要传path/url/data URL，不代用户读取其它本地文件，不借选区）。只新增inline图片；宽/高8–720pt，两项同传明确lockAspectRatio:false。核验原生图片计数、位置、尺寸、原文/其他图片与表格，WPP还必须证明嵌入而非链接。read_images_verified 读取native inline元数据；format_image_verified 必须精确expected索引和实际尺寸、WPP起止位置/Word altTextTitle（多图必须唯一非空title）；不开放删除、浮动图、任意选区或重放。


专业表格使用 format_table_verified 的精确整表值基线；可选 columnWidths（逐列pt固定总宽）、columnAlignments、headerAlignment、border、headerFillColor、cellPadding。高级布局须原生属性及单表OOXML共同核验，不能只以字体成功报告整体版式。正文首行缩进用 format_paragraphs_verified 的 firstLineIndent（pt）或 firstLineIndentChars；字符字段不支持时明确返回等效pt，不能称真实字符。WPP图像空返回不得自动换路径重放，只有原生恰好新增一张锚定嵌入图才操作尺寸。


精确数字字体仅 WPP 用 format_digit_font_verified（完整原始正文文本基线、bodyIncludingTables、Times New Roman）；Word未证明该能力不得假称。简单工作簿整列插入/重命名用 insert_columns_verified / rename_worksheet_verified，明确确认且全工作簿普通A1引用与原值验证，复杂对象则零写拒绝，绝不改用任意shift。文档同尺寸表格内容修改用 replace_table_values_verified（整表旧、新矩阵精确）。有界读取需给确切原生表/工作表/地址，保留实际coverage。
