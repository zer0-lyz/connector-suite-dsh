---
name: connector-suite-dsh
description: |
  读写用户已经打开的 WPS 表格/文字、Excel/Word 文档。
  触发条件：用户说"读一下这个表格/文档""改一下 A1 到 B10""把这个文档排版""在文档里插入一段文字/表格""格式化这个表""保存文档"，或者提到 WPS、Office、Excel、Word、表格、文档并且本机装了连接器插件。
  按 最短执行规程操作：已知绑定和能力时直接提交，完整核验回执成功就停止；不猜测文件、宿主或版本。
---

# 连接器：读写打开着的 WPS / Office 文档

## 铁律

WPS 工具只用本插件独立名称 `connector_suite_et_*` 和 `connector_suite_wpp_*`（例如 `connector_suite_et_read_range`）。无前缀的旧简写（`et_read_range` / `wpp_read_table` 等）默认**不注册**，调用会找不到工具；只有管理员在插件配置里显式打开 `registerLegacyAliases` 才有。未经用户明确授权，不自动绑定文档。WPS 配置使用 `connector_suite_wps_setup`，只在用户明确要求配置时调用。

1. **先绑定，再读写。** 没绑定的文档，读写工具一律报「没有找到绑定当前对话的在线文档」。
2. **定位后才写。** 用户未明确目标时定向读取；增量执行器负责精确预检，无需重复读取明确目标。
3. **回执已核验就停止。** 仅旧工具未提供完整验证回执、或另有独立业务断言时才定向回读。
4. **绑了多个文档时，每个工具调用都要带 `sessionId`。** 不带会报「多个文档绑定了当前对话，请指定文档」。

## 最短执行规程（本段优先于下文工具目录）

**执行所有权（必须遵守）**：允许委派给子代理，但同一文档、同一目标范围的一次写入只能有一个明确执行者；父代理与子代理不得同时写同一目标或重复发出相同计划。可并行处理明确不重叠的独立文档/范围，读取也须避免重复。子代理返回准确宿主、目标、状态、核验回执及剩余范围；父代理必须接受完整成功回执、直接交付，不自行重复写入或回读，除非发现具体失败、核验缺口或独立业务断言。未知或超时先对账，不得重放。

**完整表格首选**：一次 `write_blocks`（完整安全 tablePlanJson 缺省 incremental；推荐显式）传 `tablePlanJson` 字符串，不同时传 blocks。例如 JSON：`{"sheetName":"Sheet1","start":"A1","headers":["日期","单价","数量","金额"],"rows":[["2027-01-01",2,3,null]],"columns":[{"format":{"numberFormat":"yyyy-mm-dd"}},{"format":{"numberFormat":"0.00"}},{},{"formulaTemplate":"=B{row}*C{row}","format":{"numberFormat":"0.00"}}]}`。每列一个 columns 对象；公式列用 null 占位；可加 title/titleFormat/headerFormat/extraBlocks；复杂独立区域才使用 blocks。数字格式 null 表示保留，颜色用 #RRGGBB，尺寸直接数字，不传无关字段。预检失败一次修正全部列出的错误，明确零写方可重提；成功停止。WPS 读取错误扫描 partial/skipped 时，formulaErrorCount 仅是下限，必须明确未扫描格数；只有确有全区错误核验要求才按更小范围补扫，不重复无关回读。Word / WPS Writer 独立段落追加使用 `insertLocation:"DocumentEnd", paragraphsJson:"[\"段落一\",\"段落二\"]", executionMode:"incremental"`，不要用字面反斜杠 r/n；原段落顺序必须保留；只核对段落次序/文本时明确 fields:[index,text]、includeContainer:false，只有需要版面容器时才读取容器。WPS Writer 段落只读可用 lightweight:true, fields:[index,text]；coverage.complete 与 remaining/unreadable 明确是否读全。WPS Writer 有界分批返回 paused 时，只根据明确已核验和剩余 expectedCount 对账后继续剩余项；超时未知严禁盲重放。

1. **识别目标**：已知当前会话已绑定、host、sessionId 且 `capabilities.incrementalReady=true`，不重复列文档；否则先调一次 `connector_suite_list_documents`，以实际 `host`（`et/wpp/excel/word`）、`documentName`、`sessionId`、`boundToThisThread` 与 `capabilities` 为准。多个候选且用户未指明则问；不存在则请打开，停止。只在明确授权时绑定；不得查看源码/文件系统、安装包、日志猜版本或换宿主。
2. **定位与计划**：业务目标不明确时，仅进行必要的定向读取；用户指定完整明确范围时不额外读整文档。非空内容覆盖必须核对目标并有用户授权，逐块 `overwriteConfirmed:true`；不设置顶层覆盖。确认 host 路由（`et` WPS 表格、`wpp` WPS 文字、`excel` Excel、`word` Word）；每次使用准确 sessionId。能力回执为 `reload_required` 或 `channel_not_ready` 时停止并提示刷新/等待当前加载项就绪，不能降级或绕开。
3. **单次提交**：表格优先 `connector_suite_et_write_blocks` / `connector_suite_excel_write_blocks` + `executionMode:"incremental"`。每块指定 sheetName、局部 A1 及精确二维 `values/formulas/numberFormats`；可用 JSON 字符串矩阵（`valuesJson` 等，互斥）；连续公式可用 `formulaTemplate:"=A{row}*B{row}"`，绝对 A1 行列占位 `{row}/{col}`，或明确 `formulaRanges`（完整包含于主块或独立且不交叠）。默认 ISO 字符串按文本；需原生日期指定相应格 `yyyy-mm-dd`，文本指定 `@`。统一数字格式用 `format.numberFormat`；独立矩形一次发送，由宿主分块预检、写数据、写公式、格式、核验、重算检查。大块不要逐格调用。不支持的结构性操作使用经授权的专用工具，非增量模式不可声明增量成功。文字精确替换用 `connector_suite_wpp_replace_text_batch` / `connector_suite_word_replace_text_batch` + `executionMode:"incremental"`；每项明确原词、新词、预期数量，1–20 处独立目标，不能重叠/链式；插入用对应 `insert_text` 的增量模式，非空选区必须精确 `expectedSelection`。严禁关闭核验/失败继续。
4. **成功即停止**：增量返回 `status:"completed"` AND `blocksOk:true` AND `verification.ok:true`，无未完成范围和警告，写入、公式结果及支持格式已由宿主核验。直接结束，不再读回相同内容、不检查源码版本。若用户目标包括额外业务合计或布局，可只核对该业务断言。其他确无完整回执的旧工具才需要针对性回读。预检失败明确零写；中途失败按 `remaining/failure` 仅核验失败范围，不重放已验证块；未知或迟到回执先对账，不能重复插入。响应需明确部分完成与未执行。仅用户要求时保存。设置/安装仅用户明确要求，不自动执行。

## 常用操作怎么拆

- **改一片单元格**：目标明确时直接 `connector_suite_et_write_blocks` 增量模式；仅目标或覆盖授权未明确时先定向读，完整回执成功就停止。
- **WPS 文字里插入内容**：明确光标和文本时优先 `connector_suite_wpp_insert_text` 增量模式，成功即停止；表格或结构性插入选专用工具并核验。
- **统一排版**：`connector_suite_wpp_apply_paragraph_format_by_indexes` 按段落号批量设，或者 `connector_suite_wpp_apply_style` 套样式；表格用 `connector_suite_wpp_format_table` / `connector_suite_wpp_format_table_range`。改完 `connector_suite_wpp_read_paragraph_format` 或 `connector_suite_wpp_read_table_format` 核对。
- **保存**：`connector_suite_et_save_workbook` / `connector_suite_wpp_save_document` / `connector_suite_word_*` 对应的保存工具。**只有用户要求保存时才保存**，不要自动存。

## 环境与连通性

- `connector_suite_status`：两个后台（WPS / Office）连不连得上、当前绑了哪些文档。读写报「后台不可达」时先调它。
- `connector_suite_setup_check`：只检查一键配置做没做（Office 加载项、WPS 加载项、证书）。
- `connector_suite_setup`：真正执行一键配置。这会改 Office / WPS 的加载项配置，**只在用户明确要求配置时才调**，调之前先跑一遍 `setup_check` 把要改什么告诉用户。

## 不要做的事

- 身份/绑定未知时不要直接调 `connector_suite_et_read_range` 这类工具。
- 不要为了"确认文档在哪"去翻文件系统、OneDrive 目录或用户的下载文件夹——文档就在用户开着的窗口里。
- 不要在用户没要求时执行保存。
- 不要在没问过用户的情况下自动跑 `connector_suite_setup`。

## 大文档性能
- 只做目录/定位：WPS 文字 `list_tables {includeValues:false}`、Word `read_tables {metadataOnly:true}`；逐表使用分页。WPS 段落仅文本时显式 `fields:["index","text"]`；需核对表内归属和格式则请求相应完整信息。
- Excel 值读取默认主动传 `fields:["values"]`；需要公式/显示文本/数字格式时显式增加字段。WPS/Excel 大表先 `metadataOnly:true` 获取边界，再按明确 A1 地址分块（单次最多 100000 格，复杂文本宜更小）。查找指定地址，避免扫描不相关 UsedRange。收到 READ_RESULT_TOO_LARGE 等错误应缩小范围，而非重放写命令。
- 连续写入使用既有批量工具，保留目标文档身份、覆盖确认、公式/格式和写后校验；性能选项仅用于读取，不得降低核验标准。
