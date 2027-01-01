# Connector Suite 外部直连候选：Codex / Dot

本独立包 0.4.13-rc.standalone.4 / build25 新增不依赖DSH的本机服务，用法首先见 [STANDALONE.md](STANDALONE.md)。下文保留原DSH可选适配器和通用授权/工具说明；既有0.4.12版本、历史build和DSH配置说明不是独立模式启动要求。

## 安装与启用（仅明确授权的配置范围）

候选使用同一插件安装名 `@local/connector-suite-dsh`；先保留现用 0.4.12 的链接/锁/配置与真实包回退，不覆盖正式源码、现有加载项或 Office manifest。仅在独立候选环境或用户批准的当前 DSH 安装中安装候选包。默认关闭；在**既有插件项的 config 内合并**下列设置（不要重复声明同一个 id，保留现有配置项），加载该候选后重启 DSH：

```yaml
- id: connector-suite-dsh
  config:
    externalBridgeEnabled: true
```

原包 `cordis.patch.yml` 保持默认空 config，不会自动启用。DSH 启动日志会显示“external local authority ready”，本机专属目录 `~/.local/share/connector-suite-dsh/external/`（700）中生成 socket 和本进程 operator 能力文件（600）。不改共享宿主 token，不通过任意 HTTP threadId 下发文档命令。重新启动后原 grant 全部失效；不要在未知未对账写入时重启来绕过锁。

以下示例中 `NODE=$(command -v node)`，`CLIENT=/absolute/path/to/candidate/package/external-client.js`。确认运行的是实际候选，不使用不受信脚本。

## 本机操作员授权：只允许明确选中一个当前文档

1. 打开目标文档，Office/WPS 连接面板显示连接，实际 build 仍为 .6。不得自动接管既有 DSH 绑定。如果该文档已有 DSH/Codex/ZCode 或旧版绑定，使用现有正常界面由用户明确解除/交接，确保之前工作和锁结算。外部不自动解绑、不抢占、不跨文档猜测。
2. 本机操作员列出在线可授权文档，必须以实际 documentId、host、documentName、eligible 选择明确文档。列表元数据仅给本机 operator，不向 MCP 提供全量文档列表。

```sh
"$NODE" "$CLIENT" list
"$NODE" "$CLIENT" operator-status
```

3. 真实本机交互终端按用户明确的任务授权：客户端 codex 或 dot，范围 read（只读）、edit（读/已核验增量写）、edit-save（额外允许现有宿主的明确保存工具；standalone.3 已新增 Excel 已保存工作簿原生保存，需 ExcelApi 1.11 和 confirmSave:true；旧版仍需用户手动保存）。授权默认30分钟，最多60分钟。必须输入屏幕显示的完整确认串；非交互式命令不能授权，没有 --yes/自动确认。

```sh
"$NODE" "$CLIENT" authorize --document-id '<真实ID>' --client dot --scope edit --minutes 30
```

显示文档/宿主、授权范围、精确ID、时间后，操作员输入 `AUTHORIZE <真实ID> edit dot`。默认写入私有 `active-grant.json`（0600），CLI只输出授权元数据及文件路径，不输出 capability 密钥。已有 grant 文件不得覆盖；先撤销。可在明确不同文档时选择另一个私有 grant 文件，不能同一文档多个活动 grant。MCP 不提供授权、解除绑定、接管、安装、系统命令或任意HTTP入口。

## Dot：脚本化调用

Dot 使用已获用户许可的本机执行环境运行 CLI，而不是直接假定 ChatGPT 已注册新 MCP。真实文档和授权范围必须由用户任务明确决定；仅此文档 grant，**未来每次业务文档任务重新明确授权，不能默认授予全部文档**。文件中的 token 不读入聊天、不转发、不复制到模型参数。CLI进程自行读私有文件。

```sh
"$NODE" "$CLIENT" status
"$NODE" "$CLIENT" tools
"$NODE" "$CLIENT" command --document-id '<真实ID>' --tool excel.read_range --request-id task1-read1 --input-json '{"sheetName":"Sheet1","address":"A1:H23"}'
"$NODE" "$CLIENT" command --document-id '<真实ID>' --tool excel.write_blocks --request-id task1-write1 --input-json '{"tablePlanJson":"{\"sheetName\":\"Sheet1\",\"start\":\"A1\",\"headers\":[\"数量\",\"金额\"],\"rows\":[[2,null]],\"columns\":[{}, {\"formulaTemplate\":\"=A{row}*3\",\"format\":{\"numberFormat\":\"0.00\"}}]}"}'
```

长输入改用 `--input-file /absolute/path/to/task.json`（只读用户给定输入），不要与 input-json 同传。工具清单依 grant 限制；et/excel 表格 write_blocks、word/wpp insert_text 和 replace_text_batch 使用严格 incremental，已验证结果直接返回。彻底拒绝 legacy 降级、关闭核验、顶层批量覆盖、工具不在白名单、未知文档及所有自造身份字段。仍需按用户任务明确评估是否覆盖现有值；原生空单元格/逐块确认安全预检保持。

每次操作指定稳定、唯一的 requestId；相同 grant 的相同 ID+相同输入只复用已有命令或回执，换输入拒绝，不得盲重放。CLI退出0表示收到了通信回执，若 blocksOk/verification.ok=false 则退出2并输出原始回执；其他错误退出1，须核对 status。只有明确完整成功才停止；失败/已知缺口只复核关联范围。断线/超时未知不自动重试、不另造 requestId；查看 `operator-status`，待匹配迟到回执自动对账；候选没有强制 abandon 或释放未知锁的入口。

## Codex：stdio MCP

在本机 Codex 配置中新增命名不冲突的 server，一次配置，后续按任务显式 grant；示例 TOML：

```toml
[mcp_servers.connector_suite_external]
command = "/absolute/path/to/node"
args = ["/absolute/path/to/candidate/package/external-client.js", "mcp", "--grant-file", "/Users/your-user/.local/share/connector-suite-dsh/external/active-grant.json"]
startup_timeout_sec = 10
tool_timeout_sec = 180
```

这里 Node 路径由 command -v node 验证，不把 capability 写进配置。设定 grant 的 client 为 codex。没有 grant 时 MCP 能完成 initialize/list，只有 status、tools、call 三个受限入口，此时调用会拒绝；授权后工具列表也提供该宿主范围内具体原生工具 `connector_external_excel_write_blocks` 等。若 Codex 已缓存工具目录，可使用通用 call 与 tools，不必重新安装；新会话会重新读清单。MCP 工具公开且契约清晰：每次写入由唯一执行者执行；父代理不得重复已核验写入/回读。

## 撤销与安全模型

```sh
"$NODE" "$CLIENT" revoke
"$NODE" "$CLIENT" operator-status
```

撤销立即停止尚未派发的操作，用户已发出的实际宿主命令无法中断时严禁假称取消；已派发未知写入沿用原锁/迟到回执保护。执行后若授权失效，不再返回文档内容，仅状态通知本机操作员。另可用 `revoke --grant-id <id>` 撤销指定授权（不对文档内容做操作）。任务完成请撤销；恢复 DSH 正常绑定由用户自行选择，不自动接管。文档名/身份、会话注册实例、宿主版本/build、协议变化、离线或新的 DSH 绑定使 grant 失效；TTL 到期、服务撤销/重启均失效。授权/令牌只驻进程内存及私有本机文件。

安全边界是本机 OS 用户、同进程服务及独立 capability，不是能够执行任意命令的同一 OS 用户恶意程序；那种程序可读取本用户文件，无本地同用户 ACL 能对其提供绝对隔离。操作员能力与 grant 文件严格区分，CLI明确交互确认，MCP进程只需 grant；不许可网络调用、不复用共享宿主token、不把操作员能力作为 MCP 参数。删除授权文件不会撤销已派发写命令；用 revoke 和状态管理。

## 验收与回退

先在已明确授权的隔离测试文档执行一个只读（list/status/values），一次完整增量写入并检查原控制格或段落、稳定 requestId 同调用不重复、撤销后拒绝。且现有 DSH 对话绑定继续正常，其绑定占用的文档禁止外部 grant。完成即撤销。真实宿主安装和操作尚待实机；候选自动化测试使用真实 Unix socket、CLI/MCP 子进程和合成原生命令回执，不声称已通过 Excel/WPS 实机外部流程。Windows 不启用。回退：先结算所有命令和撤销 grant，再关闭 config.externalBridgeEnabled，停候选服务并恢复备份的 0.4.12 安装和配置，不需要改宿主清单或加载项缓存。

Excel/ET 公式前置保护：不可用 values/valuesJson 传公式并请求自动推断（即使旧 schema 描述有此选项）。含 = 开头的值默认拒绝，除非显式声明 treatLeadingEqualsAsFormula:false 表示字面文本；公式必须用 formulas/formulasJson/formulaTemplate/formulaRanges，并明确非文本数字格式（如 General 或 0.00）。真实 DCF 测试曾出现公式字面量静默通过原始值核验；此入口预检拒绝上述误用、零写入。不修改原 DSH 执行器或宿主。

### 新工作簿结构和表格格式（external.2）

edit / edit-save 新增 `et.add_worksheet` 与 `excel.add_worksheet`，一次一张显式命名的工作表。例如：
`command --document-id '<ID>' --tool et.add_worksheet --request-id sheet-01 --input-json '{"name":"DCF","activate":false}'`。
服务在同一原生文档写锁内执行 native list → add → list，校验新增名称、原有名称和原有相对顺序不变；重名（不区分大小写）、非法名、只读授权一律在变更前拒绝。成功回执含 verification.ok=true，同 requestId 不再调用宿主。失败或未核验绝不重放，应先从只读 list_worksheets 检查实际状态。原默认 Sheet1 可保留；rename/delete/clear 不开放，防止改变既有公式引用或数据。新建工作表使用现有原生引擎，不使用 Computer Use。

格式、宽高、数值/公式在已核验 `write_blocks` 一次提交，原生 block.format 支持 numberFormat、columnWidth、rowHeight、bold、fillColor、fontColor 等；公式必须以显式公式矩阵或模板+数字格式提交。单独格式用同一 write_blocks 的 address + format block（不能伪造 values）；不额外开放绕过增量核验的 format_range/format_range_batch。保存 WPS 使用 edit-save 下已开放 et.save_workbook；Excel 无专用保存工具。升级候选不改现有配置键、宿主面板和清单；需要结算旧请求、撤销旧 grant，重启候选后重新明确授权。

### 共用原生引擎 build 7（external.3）

同一源码/宿主执行器，DSH 和外部 MCP 共用。增量 values 明确要求推断 = 公式时不再降级为字面文本，预检零写；明确 formulas/formulasJson/formulaTemplate。General 与实测 G/通用格式仅精确别名等价。字体读取缺失时尝试适合指定字体脚本的真实原生字段，不能证明则仍返回缺失/失败，绝不报告通过。纯轴尺寸走实际 Range.ColumnWidth/RowHeight 的原生属性，每物理轴读回一次；不读取无关数据/字体/数值格式。完整预检分块让出 UI；纯轴批次 40s 预算只在下一原生写之前暂停，不取消进行中的 native COM 调用，已核验轴回执与阶段耗时明确。超时未知不得重放，保留原写锁、原回执迟到对账规则。外部 operator-status/status 提供 lastHeartbeatAt/progress/receiptAt；poll 活跃仅是传输活跃，不证明原写执行完毕。

升级候选时必须先结算所有现有写命令/撤销 grant，不通过重启绕过 unknown 锁。保留当前插件包与配置；安装候选后 WPS runtime/pane 需重新加载；Office manifest 保持既有 add-in ID 和 Version 0.4.0.0，仅 taskpane URL query 为 incremental.7，更新两宿主 manifest（需退出、重新加载 Word/Excel）以避免旧缓存；核实四宿主实际注册 build .7 再验收。保持外部 config 键不变，重新按实际单文档授权。若实机失败按原精确包回退，Windows 原生宿主和复杂样式仍需实测。

### build 8 / external.4：WPS ET 字体能力边界

真实 MacBook build7 已验证 249 的 266/266 公式、810格错误扫描、15轴块（2.149s roundtrip / 764ms host）均通过；唯独 title 请求 Arial 时 Font.Name 读回缺失，保存文件的实际通用字体仍宋体。不能把“setter没报错”或 script-specific NameAscii/NameFarEast 当成通用字体成功。此候选只在显式 fontName 时进行有界、只读的 native Font.Name 能力检查；整个增量计划、legacy write_blocks 或 format_range_batch 的任一字体不可读均在变更前拒绝，字段级 PLAN_FONT_NAME_UNSUPPORTED，possiblyApplied=false。支持可读宿主使用原生 Font.Name 的一次 setter 并严格同字段核验；静默忽略会失败，绝不自动重放。其它格式保持已验收路径及列宽快路径。已知不可读/不支持时，非必要字体可说明后明确省略，必要字体停下确认。并不宣称真实 MacBook 已支持 Arial。

迁移沿用相同用户授权/回退：Office manifest 的 add-in ID/Version 0.4.0.0 固定，仅 taskpane URL 为 incremental.8；实际四宿主注册 build8 后，用新的隔离测试文档验证。249 已保存、授权撤销，不修改。

### build 9 / external.5：结构删除（严格受限）、网格线显示

- 只有用户对特定工作簿、特定默认空白 Sheet1 明确授权删除，外部 edit/edit-save grant 才可调用 et.delete_worksheet，参数 {"sheetName":"Sheet1","confirmBlank":true}；禁止 force、一般/非空删除、最后一张/系统工作表，以及 Excel 删除任意表。不把其它普通空白表自动纳入范围（留待独立受控验收）。宿主单命令原生证明 UsedRange 严格 A1、值和公式为空、无合并、无形状/批注/超链接/表格/透视/查询/局部名称、无条件格式及数据验证；有限检查其它表公式与工作簿名称是否引用目标、无法证明动态引用或其它对象时拒绝。完整证明之前不会关闭提示或调用 Delete。仅此路径可绕过旧的 Sheet1 名称保护，非空、不明或最后一张不允许；原 DSH 合法 legacy 行为不变。外部在同一锁内 native list/delete/list 精确验证仅少目标工作表，稳定 requestId 成功不重跑，失败/unknown 不重放。真实WPS如果缺少任何必需 native 对象属性，将正确拒绝，不能声称已经删除。
- et.set_gridlines / excel.set_gridlines：输入 {"sheetName":"DCF","showGridlines":false}（true 恢复），严格布尔、明确工作簿及工作表，写前取得真实当前值并回读。仅设置视图网格线，绝不清除实际边框、格式、数据或公式。WPS 优先精确 WorksheetView.Sheet 与 DisplayGridlines，能枚举时保留其它视图读回对照；否则只允许明确当前活动表的 ActiveSheetView/ActiveWindow.DisplayGridlines，不自动切换，回执明确其它视图没有读回的覆盖限制。Excel 原生 Worksheet.showGridlines（ExcelApi 1.8），按指定 sheet load-sync-set-load-sync。宿主能力缺失/回读失败则明确拒绝，不宣称成功。两入口共用同一原生工具、既有写锁、请求幂等。仍需要真实宿主验证。
- 参考官方 API：WPS WorksheetView https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/et/WorksheetView/obj 和 Window https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/et/Window/obj ；Microsoft Worksheet.showGridlines https://learn.microsoft.com/en-us/javascript/api/excel/excel.worksheet?view=office-js#showgridlines 。
- 迁移保持相同插件 config 与已保存文档。Office manifest ID/Version 0.4.0.0 不变，任务窗格 URL query 为 incremental.9；四宿主实际build9 再做针对性测试。只有本人实际授权此次 249 / Sheet1，先在适当备份或隔离测试上验证；不扩大授权到其它文档、其它工作表或非空删除。

### build 10 / external.6：精确段落排版、可见工作表导航（文档第一阶段）

- WPP/Word 严格原生工具 wpp.format_paragraphs_verified 或 word.format_paragraphs_verified，仅 edit/edit-save 授权文档。输入 {"targets":[{"index":2,"expectedText":"Heading"}],"format":{"fontSize":18,"bold":true,"alignment":"center","spaceBefore":6,"spaceAfter":12}}。WPP index 从1，Word从0。只允许这五项字段、最多50个精确非空正文段落；每个目标完整原文必填，不接受选择区、替换、文本插入、宽泛样式、表格内段落。一次全计划预检，原生字体/段落属性实际写后回读，原始正文文字及既有表结构/内容保持证明；任何缺失、不匹配不报成功、不自动重放。Word/WPP 修订模式开启时拒绝。
- et.select_range / excel.select_range 现在外部只接收 {"sheetName":"历史财务","address":"A1"}，强制内部 verifySelection=true，真实活动表、实际选区回读；与后台批量计算不同，用户明确要求可见跳转时才使用，不自动逐表激活。仅在 edit/edit-save 授权文档内，既有请求ID、单写锁/未知规则照常。
- 本阶段不开放未核验的原生表格插入、格式或图片写工具。后续将以可证明定位、表格行列和值、正文与其它表不变、明确本机提供素材许可、原生图片尺寸/位置验证独立交付。禁止 selection 误写、任意文件/外部URL或任意删除。
- 迁移保留旧配置/包及已保存测试文档，Office manifest Version 0.4.0.0 保持，只更新 URL query incremental.10；四宿主真实build10注册后测试。268/MCP.docx、249 切勿被开发候选自行修改。

### build 11 / external.7：文档内精确表格（第二阶段）

- wpp.insert_table_verified / word.insert_table_verified，输入 {"location":"DocumentEnd","values":[["项目","金额"],["收入",100],["成本",50]]} 或 valuesJson（互斥），矩形最多200格，不带控制符或换行。采用实际原生文末边界，不使用选区、不向已有表或正文替换。WPP 直接原生 Tables.Add 的折叠文末范围及保守 per-cell 写入，随后全部单元格/真实边界/原全文原始文本及旧表范围核验；Word 直接 Body.insertTable，并用 Range.compareLocationWith 等原生关系判断文末，全矩阵及原段落/旧表值核验。任何错位或未核验不得重放。仅文末已实现，指定中间锚点留待单独可靠验收。
- 已明确读回的指定表格，用 wpp.format_table_verified（tableIndex从1）/word.format_table_verified（从0），输入 {"tableIndex":1,"expectedValues":[["项目","金额"],["收入","100"],["成本","50"]],"format":{"headerBold":true,"fontSize":11,"cellAlignment":"center"}}。整个表格精确原值必须匹配，整表要求的属性前置可读，逐格真实读取实际字体/对齐，原文、原表数据及其它表结构保持。现阶段仅这3项可验基本格式，非空表删改、随意合并/任意边框或宽高等未开放。
- Office manifest Version 0.4.0.0不变，URL query更新为incremental.11。文档图片仍为下一阶段：既有WPP file/path/url 和任意选区工具不开放，需许可素材及有界原生定位、读取、尺寸验证。未宣称真实宿主通过，本机验收需明确目标副本、原文本及旧表控制。

### build 12 / external.8：仅提供图片字节的原生文末图片（第三阶段）

- 本次新增 wpp.insert_image_verified / word.insert_image_verified：{"location":"DocumentEnd","imageBase64":"用户已明确提供/授权的 PNG 或 JPEG base64 字节","width":120,"height":80,"lockAspectRatio":false} 。Word可选用户允许的唯一 altTextTitle（≤100字符），WPP不传。只接受规范base64、≤2 MiB、受限PNG/JPEG标识/头及尺寸（≤8192单边且≤1600万像素），不接受任意本机path/URL/data URL/选区、不会替用户读取文件；其它格式和压缩容器禁止。若用户明确给定某本地图片，由获准的客户端读取该单文件后传字节，禁止通用文件读取入口。模型/MCP只有图片字节，没有本机文件路径权限。
- 在同一服务器原生请求队列中验证图片字节。Word直接传base64；WPP使用服务器生成进程私有0700目录、0600临时PNG/JPEG文件，不接受任意路径，调用一次原生 InlineShapes.AddPicture（LinkToFile=false、SaveWithDocument=true、绝对折叠Range）。必须原生证明Type=3为真正嵌入图片才报告成功，链接图片/OLE/其它inline对象不冒充图片。已证明嵌入的终态或匹配迟到回执、明确未写的失败或未派发取消才删除素材；未知或不证明嵌入的可能已写结果保留私有素材（避免可能链接断裂），上限32份未清理。不会重复写入、不会读取外部网络。显式成功回执可查材料SHA，非原始字节。
- read_images_verified 返回有限原生inline picture清单及尺寸、位置（WPP）/title（Word）等证明，不返回本机来源路径、不抓图。format_image_verified：WPP expected包含原生index(1-based),start,end,width,height，Word expected含index(0-based),width,height,altTextTitle（多图必须唯一非空title）。输入新的width/height/可选lockAspectRatio，以真实原生属性核验；两尺寸同时设置需明确false。无删除、任意选择/浮动图/任意图片文件读取能力。不完整/失败回执不要重放。
- 原生文末定位、正文和旧表、旧inline图片对照通过才报成功，浮动对象并未做完整视觉验证；真实MacBook WPS/Office仍待实测。Office保留清单ID/version 0.4.0.0，只更新 URL query incremental.12。原生接口依据：WPS InlineShapes.AddPicture 和 InlineShape.Type https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/wps/InlineShapes/member/AddPicture ；Word Body.inlinePicture 原生API https://learn.microsoft.com/en-us/javascript/api/word/word.body?view=office-js 。


### build 13 / external.9：ET 后台调度及全批预检安全停点
- 70格/10块真实历史产品工作表任务在预检阶段出现约60秒/块的进度间隔：不能将活跃poll或前台显示等同于 native 执行进展。该观察符合隐藏WebView零毫秒计时器节流，尚需真实前后台A/B确认。
- 一般ET增量批次不再每块等待固定 setTimeout(0)；小批以微任务检查点推进，工作实际超过100ms且页面非隐藏、支持MessageChannel时才做任务级让步。隐藏页不依赖其定时器或任务通道。原生同步调用仍不可中断。
- 所有ET批次在全批预检加40秒安全停点；预检超预算在已返回检查点停止，零写且明确剩余范围。未收到宿主回执不解锁、不重放，不延长超时。
- 进度细分 yield、target_guard、prepare_write、prepare_format、native_snapshot；仅诊断技术阶段，不额外暴露文档内容。与实际原生回执结合判断，不能假称已恢复后台稳定性。


### build 14 / external.10：工作表隐藏/恢复、原生链接图表
- et/excel.set_worksheet_visibility：{"sheetName":"历史财务","visible":false}，true恢复。真实全部工作表名称顺序及可见性写前后核验；仅普通工作表，VeryHidden、系统、最后可见普通表拒绝。不修改任何单元格内容或引用，不主动激活。WPS 使用 Worksheet.Visible，Excel 使用 Worksheet.visibility（ExcelApi1.2）。WPS list_worksheets 在可读时报告 visibility。
- et/excel.create_chart_verified：{"sheetName":"历史财务","name":"RevenueTrend","title":"收入趋势","chartType":"line","sourceRange":"A1:C6","anchor":"E2"}。首行标题、首列类别、其余数值系列（2–200个数据行、1–8系列；pie限1），column/bar/line/pie；宽高100–1000点，默认360×240。仅同工作表的局部范围，禁止外链、 literal 数据、重名，不删除/替换图表。WPS AddChart2 单次原生操作 + Series.Formula 验真；ExcelApi1.15 getDimensionDataSourceString 核验实际类别及数值范围。保持源数据及已有图表；实际回读失败则明确可能已插入，不重放。读取 et/excel.list_charts_verified 使用确切 sheetName，返回真实图表数据源。
- 实机未覆盖。本候选也包含 build13 的后台降固定定时器修复，须在旧未知操作终态后再安装实测。


### build 15 / external.11：WPP 表格文末与表后图片原生边界修复
- 真实 build14 12个原段落加7×4表：28值物理正确，表样式28/28通过，但插入回执误报原文/位置；后续原生只读原文及表格确认，最后原段末488，表首段488–491，全文47段、末段686–687。图片表后插入预检零写拒绝，保存成功。不重插已存在表。
- 修复：原生 Range.Start/End 与 Content.Text 原始长度不再强制等价；表格控制符可能导致坐标映射不同。验证原生末尾段落标记，精确折叠范围，完整原文prefix及尾部suffix，保留原表结构/全表值及图片真实嵌入类型/尺寸。原生 Range.Text 无法获取时仅允许旧原始offset严格等价证明；矛盾证据不降级。
- 图片优先官方 Document.InlineShapes.AddPicture；仅该集合没有方法才检查文末 Range.InlineShapes 的同一官方方法；false,true及本机暂存素材字节，禁止任意路径、Selection或浮动图。缺少原生能力明确零写拒绝并返回不含私有内容的边界诊断数值。实际 WPP/Word 仍需新副本验收。


### build 16 / external.12：专业表格、正文缩进及图片空返回诊断
- 正式表格仍使用 wpp/word.format_table_verified，精确整个表的 expectedValues。新增 format.columnWidths（单位pt，逐列，固定总宽）、columnAlignments（逐列）、headerAlignment（覆盖首行）、border:{color:"#000000",width:0.5}（六边单线）、headerFillColor:"#DCE6F1"、cellPadding:{top:2,bottom:2,left:4,right:4}。例 7×4 的 420pt 宽可传 [150,90,90,90]，columnAlignments:["left","right","right","right"]，headerAlignment:"center"。高级属性必须有真实原生单表 OOXML 基线及写后证明，包括正值固定tblW、完整tblGrid、每格tcW及无异常gridSpan、边框/底色/边距。仅局部格式通过或宿主读值正常但XML宽度0，仍不算成功。复杂不规则/合并表或不可读字段零写拒绝。Word和WPP实机均需复验。
- wpp/word.format_paragraphs_verified 精确 targets 支持 firstLineIndent（pt）或 firstLineIndentChars（0–4，互斥）；WPP优先实际可读 CharacterUnitFirstLineIndent，若不可用，以真实字号换算并明确结果 unit:equivalentPoints（11pt×2=22pt），Word明确点值等效，绝不伪报字符字段。未指定的标题/表格段落不操作。
- WPP图片一次原生AddPicture后重新枚举库存，不依赖返回对象；只有恰好+1且新对象原生位置/Type3正确、其它对象未变才调尺寸。空返回且库存不增报告明确无效果观察与可能已应用保护，禁止自动重放。可显式指定 materialPresentation:"nativePath"（默认）或 "fileUri"（由服务器暂存素材构造，不能输入URL/路径，单独人工确认复测）。不放宽图像材料授权。
- 数字字体精准run专项另做；本版不宣称能直接完成所有数字Times New Roman。 


### build17 / external.13：数字字体、全面有界读取、精确结构和表值
- WPP wpp.format_digit_font_verified：{"scope":"bodyIncludingTables","expectedDocumentText":"从完整read_document_text取得的精确全文","fontName":"Times New Roman"}。全部正文及表内段落可见字符覆盖，原生数字/非数字连续片段Text与坐标精确，数字Font.NameAscii设置并回读、所有非数字片段已读字体字段保持；原文/表范围不动。混合或不可读字段、范围不确切零写拒绝。Word暂无等效任意数字run准确位置与非数字字体完整证明，不伪称支持。
- ET/Excel insert_columns_verified：{"sheetName":"FCFF","column":"B","count":1,"confirmInsert":true}；rename_worksheet_verified：{"oldName":"FCFF","newName":"Forecast","confirmRename":true}。普通简单工作簿，12表/10,000格以内，全原生值和普通本地A1公式引用与结果验证，复杂名字/图表/对象/合并/数据验证/条件格式或动态/外部语法零写拒绝。仅原生整列单次插入/精确重命名；不是局部移位、手工公式重写或复杂模型全格式证明。249旧FCFF任务不自动继续。
- WPP/Word replace_table_values_verified：完整精确expectedValues与同形状values；仅变化格，其他表及正文原值回读，未宣称完整run样式覆盖。
- 32个明确匹配的有界读取原生能力新增；确切表/范围/段索引及预算，原始coverage/warnings保留。修复 visibility 写命令未知状态必须持锁；不自动重放。
- 231定义/221实际DSH注册/96外部直接候选，58部分等效、47仍待适配、20高危不默认外露；10仅schema、5新增原生缺项。完整逐条映射/证据/批次见 MCP_NATIVE_CAPABILITY_CLOSURE_BUILD17_20270102.csv 和 MCP_NATIVE_CAPABILITY_CLOSURE_PLAN_20270102.md。绝非全面实机完成。

### build18 统一能力目录
当前实际目录140个受授权原生工具（ET30、Excel34、WPP47、Word29），与264个DSH真实源码登记同用原生执行器。104个旧登记能力有受限子集等效、20个不默认外露；工具数不等于所有旧参数或实机验证。新增工具包括冻结/标签/精确批注/导航、安全表格合并/结构/数据验证/Excel Table、图片和形状、精确正文/表格样式、行列/段落锚点、WPS精确文字格式。外部仅列本宿主和授权范围；文档级授权、独占写锁、未知不重放和材料限额照旧。每项参数以tool schema为准。完整映射及实机验收边界见源代码开发记录。

### build19 WPS 表格宽度及嵌入图修复
真实build18 ET导航、隐藏恢复、连接图表和WPP正文缩进/数字字体通过；WPP原生列宽及图片失败。build19新增142个直接MCP（WPP49），只针对这两个实际故障，不改已通过的249功能。宽度先调用 inspect_table_widths_verified 获取完整native物理宽度与几何，再由明确旧值/宽度及confirmWidthRepair的 repair_table_widths_verified 调用单一 native Cell.SetWidth（左对齐固定点数表），绝不自动重放。图片可明确 materialPresentation:hostTemp，通过WPS自身FileSystem临时目录逐字节写读验证，再单次原生嵌入；未知回执保留素材状态、不重放、不开放任意路径/URL。真实宿主是否支持仍待独立测试。

### build20 对齐与无文档写入的素材诊断
实际build19 WPS 268物理宽度诊断已读取7×4且发现全部行居中，安全拒绝修宽；新增单独 wpp.set_table_alignment_verified，显式真实旧值、宽度及行对齐快照，Table.Rows.Alignment 一次设置并验证其它宽度/全文/表结构不变。成功才重新inspect和明确提交width-only。图片hostTemp实际二进制读回不匹配，新增 diagnosticOnly:true 仅测试原生临时文件写读及清理，绝不插图；诊断返回类型长度首个差异码值及源摘要，不输出原始base64。宿主、命令存储和外部错误出口递归素材遮盖，真实命令与幂等摘要不变。不猜Mac桥编码，图像真实能力仍未验证。143个直接外部MCP，WPP50。

### build21 原生签名扩展读回精确兼容
真实build20 WPS ReadAsBinaryString 读回长度一致，expected 0x89→actual 0xFF89。因此逐字节验证只接受原byte或高byte的确切signed8Bit扩展（不接受任意高位掩码），返回编码模式和扩展数量。先 hostTemp+diagnosticOnly 安全验证，真实全字节通过后才另行授权单次插图并保存核验，不声称真实插图已通过。居中表Rows.Alignment实际setter无效，保留该未通过结果，不继续盲改表格。

### build22 唯一嵌入对象标记回执修复
真实build21 WPS 原生图像嵌入成功，保存media与授权原图字节及像素完全一致，原12段及28格保持；宿主Content.Text将唯一新增type3内嵌对象显示为/造成误报。build22仅接受精确原生单字符对象及全文前后缀、表/段落及图片/浮动库存不变的特例，不全局忽略斜杠，不重插原文档。实际WPS布局精确列宽仍未通过；Excel/Word等新扩展非本轮实机。此候选仅自动回归，未部署。

### build23 精确逐行原生对齐诊断候选
仅重新验证曾失败的WPS正式表格列宽及已成功图片回执。inspect_table_widths_verified 返回nativeCapabilities只读诊断；set_table_alignment_verified 新增显式 alignmentMethod:"individualRows"（不自动切换aggregate），每个Row.Alignment只写一次并立即核验全部物理宽度、原文、其它行/图/表、XML非对齐内容。全部确认左对齐才重新inspect后执行原Cell.SetWidth专用修复。真实仅在独立授权副本验收；Range.WordOpenXML只读，未证明的InsertXML不调用，FormattedText备选尚未实机证明。143个直接工具不变。

### standalone.3 / build26
Excel 原生 save_workbook 新增在 edit-save grant 中，仅已有保存地址、非只读、ExcelApi1.11，显式 confirmSave:true 后调用并核验 isDirty=false 与文档身份不变，未知不重放。可选DSH客户端授权/配置与隔离说明见 STANDALONE.md，不需要DSH进程来运行MCP。

### standalone.4（build26不变）
CLI version 与 MCP connector_external_version 无需任何文档grant，匿名显示真实客户端、运行服务、观察到的宿主build和匹配状态；服务离线或旧服务缺字段明确null。支持稳定软链接路径直接启动，不需Node preserve-symlinks参数。版本管理见 STANDALONE.md。
