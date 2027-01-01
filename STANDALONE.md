# Connector Suite MCP 独立本地服务候选（Mac）
版本 0.4.13-rc.standalone.4 / 宿主 build 20270101-incremental.26。基线为已验收 build24 (a94fbfb)。不依赖 DSH 正在运行、其对话、上下文或模型。Office/WPS加载项仍通过同一个原生执行器，工具没有另编一遍。

## 安装、迁移、后续更新
1. 结算旧 DSH 插件全部任务（包括未知回执），撤销外部授权，保存/关闭 Office/WPS 测试文档。任何仍绑定 DSH 的文档由原 DSH 正常解绑、明确交接之后才可以授权。退出 DSH，或禁用其 Connector Suite 插件。不能让两个连接服务并行争抢40260/40261和原始文档。
2. 本候选仅本地包，不从网络自动更新。Node 20+，按交付 SHA256 验证压缩包；解压到版本专属目录，例如 `~/Library/Application Support/Connector Suite MCP/0.4.13-rc.standalone.4/package`（保留原 DSH 安装、配置和备份，绝不覆盖）。无需 npm 依赖、无需启动 DSH。加载项注册沿用既有ID、Office manifest Version=0.4.0.0、固定本机端口和证书；加载项既有名称与ID不改以兼容已嵌入文档。Office URL build26 仅改变缓存标识。
3. 在本机终端执行（两个参数路径务必加引号）：
   ```sh
   NODE="$(command -v node)"
   PKG="$HOME/Library/Application Support/Connector Suite MCP/0.4.13-rc.standalone.4/package"
   "$NODE" "$PKG/standalone.js" setup --dry-run
   "$NODE" "$PKG/standalone.js" setup-status
   # 仅在用户确认安装且需要更新本机加载项注册时执行，需交互终端
   "$NODE" "$PKG/standalone.js" setup --apply
   "$NODE" "$PKG/standalone.js" start
   "$NODE" "$PKG/standalone.js" status
   ```
   已有可信证书可复用。缺失/不可信证书需在本机明确确认信任，系统提示时由用户核验操作；不自动以管理员运行。两个端口都成功占用且Unix socket私有才就绪；端口冲突整个启动失败，不启动半套。Mac本机后台当前用户运行，不监听非环回；HTTP 40260和HTTPS 40261仅原生加载项生命周期/静态文件，MCP写入只通过私有Unix socket。
4. 重开WPS/Office；确认加载项实际注册build26、打开隔离验收文件，连接器页面提示本机授权而非DSH绑定。原DSH文档绑定文件只读加载，已有/残存绑定仍阻止文档授权，不因离开DSH自动消失。
5. 标准stdio MCP配置（Codex示例）：
   ```toml
   [mcp_servers.connector_suite_standalone]
   command = "/absolute/path/to/node"
   args = ["/absolute/path/to/versioned/package/external-client.js", "mcp", "--grant-file", "/Users/your-user/.local/share/connector-suite-dsh/external/active-grant.json"]
   startup_timeout_sec = 10
   tool_timeout_sec = 180
   ```
   Dot可用同一CLI `external-client.js list` / `status` / `command`。服务启动不等同全局授权；明确目标文档ID、client、scope、TTL后，仍必须在本机交互终端输入精确确认串（EXTERNAL_ACCESS.md）。无需DSH对话，任何助手均不能通过MCP自行创建或扩大grant。
6. 常用操作：
   ```sh
   "$NODE" "$PKG/external-client.js" list
   "$NODE" "$PKG/external-client.js" authorize --document-id '<真实ID>' --scope edit-save --client dot --minutes 30
   "$NODE" "$PKG/external-client.js" tools
   "$NODE" "$PKG/external-client.js" command --document-id '<真实ID>' --tool et.read_range --request-id check-1 --input-json '{"sheetName":"Sheet1","address":"A1:B2"}'
   "$NODE" "$PKG/external-client.js" revoke
   "$NODE" "$PKG/standalone.js" stop
   ```
   同一请求ID只复用原命令/回执，未确认不能重写；任何queued/dispatched/unknown与未撤销grant使正常停止拒绝。不得kill -9绕过锁。正常stop后再切包、重新检查manifest和注册。所有grant都必须重新授权。
7. 独立服务进程可由当前用户手动后台start，或交给登录后的用户级LaunchAgent（可选，需用户批准后再配置）。LaunchAgent应运行 `node /absolute/versioned/package/standalone.js run`，不使用sudo；只在正常退出/启动前确认旧任务已收口，**KeepAlive=false**，不可自动重启异常进程。此次未安装任何LaunchAgent。
8. 断电/强退等异常退出必留私有 standalone-running.json 标记。后续start fail-closed，即使端口空闲。不能自动删除此标记；先确定旧进程确实结束，独立复核最后操作的实际文档值/回执和授权范围，用户明确确认无未知写入后由操作员处理标记。没有强制解锁MCP工具。旧grant文件只能经撤销/明确已失效确认处理，不得拿来恢复授权。
9. 回退：全部任务结算、撤grant、正常stop；恢复原DSH插件安装及原manifest、启用其Connector后重新打开宿主。原0.4.13-rc.external.20包保留。纯MCP模式仅加载已有绑定；可选DSH客户端明确绑定/解绑时由独立服务唯一持久化合法绑定数据，回退前先解除测试副本绑定，不盲目覆盖新合法绑定。独立服务与DSH旧版（不识别独立marker）不能同时抢占端口；新可选DSH适配器显式 authorityMode: standalone-client 时只当客户端（下一节）；默认旧自托管模式仍检测marker并退避。退出异常不得借旧版接管而绕过锁。

## 统一开发架构（不是两套工具）
- `assets/shared/{toolSchemas,officeToolSchemas}.js` 保留原生参数/说明这一份权威schema；真实handler仍为WPS main.js、Office taskpane.js；加载项注册时直接从自身handler map生成当前宿主能力，删除重复手写广告列表。唯一 `capability-policy.js` 是逐能力稳定ID、DSH注册、MCP校验类型、最小权限、读/写、核验、明确限制原因及部分替代的审核政策。 `capabilityRegistry.js` 将schema与政策合并、验证所有记录完整，两个适配器只从这里取能力。新增一条schema但不写明权限/核验/限制即启动与CI失败。不会为“同步”自动把危险原生命令开放。
- 新增一个Excel原生保存能力后317个schema（278四宿主document + 39管理/跨文档），268个实际DSH原生注册；144个MCP直接开放（ET30/Excel35/WPP50/Word29）。其余有部分等效或显式未开放原因，不宣称全等价。跨文档、任意删除、任意文件/URL、不具备原生核验、内部身份/绑定控制等仍禁止盲放。各能力的限制/替代在注册表中可审计。MCP每项仍经原有schema字段清理、精确文档grant、唯一写锁、宿主实际回执；DSH继续用真实对话身份。
- 同一能力开发流程：增加/更新共享schema及原生handler → 修改唯一policy记录（新增可安全开放能力同时声明对应DSH+MCP，无需第二套白名单；如不能等效，写清理由）→ 增加具体参数/宿主回执的正反回归 → 自动检查schema、适配器和handler覆盖 → 打包同一commit、同一build → 两种入口隔离实测。安全策略变化兼容旧schema时保留现有工具ID，破坏性变更引入新版本工具ID及适配说明，不把未经验证的旧参数映射成成功。
- 已具备具体核验工具仍共享原生引擎，不改实际已验收表格或图片能力。独立服务新测试用真实Node子进程、HTTP宿主协议、Unix socket、真实stdio MCP、原生合成回执及严格授权隔离；这不替代真实Office/WPS宿主验收。standalone.2 MacBook四宿主真实基本读写已通过；新build26 DSH客户端与Excel保存实机仍待根线程执行；Windows独立授权传输尚不支持（须用户级命名管道ACL、明确操作员认证和同等崩溃互斥；不能拿Mac结果冒充），既有DSH Windows执行器不改。

## 自动验收证据
独立子进程无需DSH，四宿主通过实际HTTP（ET/WPP）与测试证书受信的HTTPS（Excel/Word）注册、poll、回执；实际CLI/stdio MCP、单文档授权、幂等、互斥、撤权、活跃/未知保护与异常退出标记。排除唯一新增Excel保存后，原有工具契约序列化结果与build24 SHA256完全相同：24dd69c27495f7e52591ea7a01d7623e49dd2c2706f6dcd5bda5a04a3d547562。此处的宿主回执为隔离合成，不是四宿主实机输出。

### standalone.2 加载兼容性专项
MacBook standalone.1 已实际启动，但 setup 将 WPS 已工作的两条 enable_dev 入口改回 enable；独立 HTTP 对 ribbon/runtime/main 等静态 HEAD 探测也实际403，GET为200。standalone.2 保留相同名称、类型、规范地址的既有有效 publish 行和已确认 auth 缓存原始字节，只补原有静态资源的 HEAD（无主体，无任意API），不改变真实原生执行器、宿主build25、Office manifest 或许可范围。地址迁移不继承原开发模式；重复/不可判定入口拒绝。已被 standalone.1 改掉的 enable_dev 需经用户授权，在 WPS 全退出时只按已有备份恢复本插件两条属性；新 setup 不盲猜未存的模式。根线程实机复验决定最终原因与通过状态。


## standalone.3：DSH 可选客户端，仍只有一个 authority
- 独立服务运行时，原 DSH 插件不再有第二套通道。要使用新的可选DSH入口，请先在本机终端执行 node /绝对路径/package/standalone.js enable-dsh，交互输入完整确认串 ENABLE DSH CLIENT。独立服务生成 0600、仅当前服务实例有效的专用适配器凭据；不输出秘密、不创建任何MCP grant。正常服务重启后需重新启用，DSH 单独退出重开不会让它失效。可用 disable-dsh，输入 DISABLE DSH CLIENT 明确撤销适配器权限（有在途/未知工作则拒绝）。
- 用同一候选源码的DSH适配器包作为 DSH Connector Suite 插件，合并现有插件项配置（不能重复声明id）：config.authorityMode: standalone-client，config.externalBridgeEnabled: false。DSH 新模式不监听40260/40261、不创建自己的external socket、不直接操作本地绑定文件。DSH真实工作区/对话上下文核对后，经同一私有Unix socket的专用有限RPC，执行既有 connector_suite_list_documents → 用户明确授权 connector_suite_bind_document → 对应 connector_suite_*_* → 核验成功停止、需要交接用 connector_suite_unbind_document。所有绑定、文档、队列和写锁在独立服务内。子智能体仍继承根对话；不允许自行绑定或对账。旧DSH模式不允许与独立服务同时持有本机端口。
- 适配器凭据是本机用户明确委托给可信DSH插件进程的单独权限边界。独立服务不能自行访问DSH进程的Host目录，身份由真实DSH执行环境校验，不能从模型参数、外部grant、加载项token或HTTP请求声称身份。与其它本机权限一样，能执行任意代码并读取当前用户私有文件的恶意同用户程序并非可隔离威胁。任何网络/任意HTTP工具入口仍禁止。新DSH绑定拒绝占用中的MCP grant或未对账写，反向同样拒绝；不同授权文档可分别处理。DSH退出不影响独立服务。
- 可选DSH侧栏展示状态和列表，不能以HTTP声明的对话号执行绑定或原生命令；绑定/解绑由真实DSH对话工具发起，配置由独立本机CLI发起。独立模式DSH对账只接受真实匹配迟到回执，不开放abandon/force操作。
- 原生Excel保存 excel.save_workbook（DSH connector_suite_excel_save_workbook），输入 {"confirmSave":true}。仅已有保存地址、已保存且可写工作簿，ExcelApi 1.11，实际 Workbook.save("Save") + sync，并读回 isDirty=false、身份不变、previouslySaved=true；ExcelApi 1.9 提供 isDirty/previouslySaved。拒绝新建未命名工作簿自动另存。MCP仅edit-save grant可调用。此回执证明宿主保存状态，实际持久文件内容仍需实机复验。API依据 https://learn.microsoft.com/javascript/api/excel/excel.workbook 。旧143工具的公开契约不变。

### DSH 本地依赖兼容与回退
独立安装包正式名 @local/connector-suite-mcp；DSH现有本地依赖名 @local/connector-suite-dsh 不改，故从同一commit、同一独立tarball自动派生兼容名称包（除 package.json name 外所有包文件逐字节一致）。不需要把MCP包改名冒充DSH依赖，也没有第二套开发源码。DSH客户端候选用兼容名称包替换原既有插件依赖的版本化副本：先保留旧包、安装指向、lock与原config，不添加第二个同ID插件，不写死新路径到原文件；用户授权的本地DSH安装流程中更新依赖/lock/指向，明确 config.authorityMode: standalone-client、externalBridgeEnabled:false。先停止并退出旧DSH宿主（旧版尚不识别独立标记），新DSH只在独立服务已就绪后启动。禁止对外发布或自动安装LaunchAgent。本次候选不修改用户MacBook。拒绝安装、加载、绑定或保存实机失败时，保留standalone.2可回退；先明确解绑DSH测试副本、撤外部grant、结算命令并正常停止服务，再退回旧独立包及其manifest/build，或在完全停止独立服务后恢复原DSH自托管包和配置。不能借回退绕过未知锁。

### 真实与隔离验收边界
standalone.2 MacBook真实四宿主：DSH完全退出，ET 6格含公式写入0.353秒、保存成功；WPP两段0.295秒并保存；Word原85段到87段0.824秒并保存；Excel 6格0.166秒和真实回读，原当时没有MCP保存而由原生界面保存，独立核验格值不变。全部授权撤销、0锁。standalone.3 新DSH客户端真实隔离双进程及Excel保存mock测试通过；真正MacBook DSH宿主插件加载与Excel新保存命令仍待实机。


## standalone.4：版本状态与持续维护
本版仅修复版本可见性与稳定软链接入口，原生宿主仍 build26，Office/WPS加载项与 manifest 字节不变。MCP initialize serverInfo.version 是实际加载的本地客户端发行版本，不是MCP协议版本。无需文档授权即可使用 external-client.js version 或 MCP 管理工具 connector_external_version：返回已加载客户端版本、真实运行的独立/DSH宿主服务版本、匹配状态、服务要求的宿主build、在线宿主实际build的匿名聚合（无文件名、路径、ID、内容、绑定、授权凭据）。旧服务不认识此管理请求时只读回环健康数据；无法证明实际宿主build时返回null，服务未连接时不猜版本。原有144个原生业务工具、DSH 268工具不变。DSH既有status同时显示客户端和实际服务版本及一致性。
版本维护建议：每个发行版本存入一个版本专属根目录，例如 releases/<版本>/mcp/package（独立包）及 releases/<版本>/dsh/package（兼容DSH依赖名称包）；同一 current 软链接指向完整版本根，Codex稳定配置 node .../current/mcp/package/external-client.js mcp，DSH既有同ID本地依赖指向 .../current/dsh/package。Node不再需要 --preserve-symlinks-main。保持两个包相同commit/build；先结算所有命令、撤授权、正常停服务及DSH客户端，再原子切换一个current链接，必要时更新DSH锁/本地依赖解析，重启独立服务及DSH/Codex MCP客户端（旧进程不会因软链接切换自动替换内存代码）。用 version 工具核对实际版本和匿名宿主build，匹配才继续。宿主build不变的仅服务升级不重装Office/WPS；build变化按独立setup预检并重载宿主。任何未知命令/异常标记不得通过切链绕过锁。需要回退时同样正常停止后切回备份版本并复验。不自动联网更新、发布或安装LaunchAgent。
