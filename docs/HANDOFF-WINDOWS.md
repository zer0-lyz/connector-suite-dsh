# Windows 适配交接

给在 Windows 上做适配的 agent。**动手前先读完这份文档**，它记录了哪些代码是 macOS 专属、哪些是对外契约不能动、以及哪些事我没验证过需要你自己在实机上确认。

## 当前交接状态（先读）

**Windows 尚未实现完整适配，也未实机验证；不得宣称 Windows 可用。** 本交接对应 `main` 上 v0.2.1 的本次提交；原文的 `v0.2.0-macos`/`11afbb6` 是历史基线，不包含本次全部保护实现。旧行号只对应历史版本，定位请搜索函数名。

### 证据等级与边界

- **macOS 宿主实测基线**：已有 WPS 表格/文字、Microsoft Excel/Word 的基本读写和回读验证，范围仅为宿主内存中的写入/回读；**未验证保存、关闭后重新打开及持久化**。这不等于全部工具、文件类型或版本均已验收。本次交接未重新运行宿主实测；记录具体宿主版本、文档、操作及结果后才能扩大结论。
- **WPS 结构保护**：macOS 真实 WPS Writer 宿主已复测行数不匹配时默认拒绝和显式允许结构变更；未验证保存重开。`assets/wps-addin/main.js` 的 `wpsConnectorWppReplaceTableValues` 对列数不一致报 `TABLE_COLUMN_MISMATCH`；行数不一致默认报 `TABLE_ROW_MISMATCH`，只有 `allowStructuralChanges: true` 才增删行。此保护特指表格替换的行列结构，不是所有 WPS 操作的通用保护。`test/wps-wpp-structural-fallback.test.mjs` 另以 VM 模拟表格验证拒绝、显式允许增行及末尾标记处理；自动测试不代替真实宿主持久化验证。
- **Excel 覆盖保护**：macOS 真实 Excel 宿主已复测占用的 `formulaRanges` 在未确认时被拒绝，未验证保存重开。`assets/office-addin/taskpane.js` 的 `excelWriteRange`/`excelWriteBlocks` 在未显式确认时检查目标非空，包括主区域及独立 `formulaRanges`；单次支持 `previewOnly`，覆盖需 `overwriteConfirmed: true`，批量可按块或请求确认。`test/excel-write-overwrite-regression.test.mjs` 用模拟 Office API 检查公式区域覆盖、尺寸不匹配以及失败块不泄漏到后续块。这不是其他 Excel 操作、并发编辑或事务回滚的全局保证；确认前须核对预览和目标，写后回读。
- **自动测试结果与环境分别报告**：本次 macOS `node --test` 已报告 122 通过、0 失败、0 跳过；它是自动测试结果，不是 Windows 实测。Windows 重跑时记录实际 Node、系统、通过/失败/跳过数；尤其 macOS 专用 setup 测试在 Windows 跳过。自动测试不能代替 Windows 真实安装、读写、安全和持久化验证。

### Windows 开发和验证清单

1. 先确定 Windows 的 Office sideload、WPS 注册、宿主版本与信任流程，核实真实路径和权限；不要从 macOS 目录类推。设计隔离的专属证书与注册，保留旧版加载项及数据，备份共享配置并验证失败恢复。
2. 适配 `setup.js` 平台守卫、证书生成及信任、Office 清单和 WPS 注册；补 Windows 路径的盘符大小写、UNC、分隔符、符号链接/junction、路径穿越和旧目录隔离测试。不得为了通过测试放宽证书目录与 XML 校验，保持拒绝 DTD/实体及外部资源。
3. 明确 OpenSSL 获取、签名及供应链，证书仅在用户知情授权下安装到适当信任范围；避免默认管理员权限、系统全局信任和泄露私钥。确认端口占用、TLS 重载、卸载和证书撤销流程；共享 WPS 注册文件的跨进程并发修改仍有风险。
4. 适配并验证剪贴板、运行态路径及既有绑定迁移；保护会话绑定、令牌与来源校验，禁止把测试凭证、真实文档内容写入日志或仓库。备份和临时证书必须隔离、可清理。
5. 新增 Windows 自动化：真实证书生成/校验与隔离信任模拟、注册和清单的成功/失败/回滚、XML 恶意输入、路径逃逸、覆盖保护和 WPS 结构保护；保留 macOS 回归。模拟测试与需要真实证书库、Office/WPS 的测试单列，不能对真实机器静默安装根证书。
6. Windows 实机使用可丢弃的文档和干净用户环境：分别安装、信任、重启、打开 WPS 表格/文字及 Excel/Word，绑定指定文档；分别读取、写入、保存、关闭重开后回读；测试多文档路由、另存及离线恢复。WPS 表格替换分别测同尺寸、列数不匹配、行数不匹配默认拒绝和授权后增删；Excel 分别测空区域、占用主区域、占用 `formulaRanges`、预览、明确确认、批处理失败隔离。逐项记录宿主版本、步骤、预期、实际、失败与未测项，勿在生产文件测试。
7. 回交接时附变更清单、命令与测试输出、跳过原因、四宿主真实证据、安全/安装风险和未完成项；只有逐项实测通过才能限定范围描述已验证，绝不将自动化通过视为 Windows 整体可用。

## 历史起点（以下为旧基线，行号及结果需重新核对）

| 项 | 值 |
|---|---|
| macOS 已验证基线 | tag `v0.2.0-macos`（提交 `11afbb6`） |
| 仓库 | `https://github.com/zer0-lyz/connector-suite-dsh.git`（私有） |
| 包 | 历史基线 `@local/connector-suite-dsh` v0.2.0；当前交接目标 v0.2.1，版本以实际 `package.json` 为准 |
| 运行时 | Node ≥ 20（开发机实测 v24.14.0），DSH ≥ 0.2.0 |
| 历史测试基线 | 旧版本曾记录 `node --test` → 107 通过 / 0 失败；不适用于当前工作区 |

历史交接记录了 macOS 安装、配置、打开加载项及绑定；已知基本读写实测仅覆盖内存写入和回读，保存后重开持久化未验证。

## 分支约定（历史建议，需先与维护者确认）

原交接建议从 `v0.2.0-macos` 建 `windows` 分支并向 `main` 提 PR；该标签不包含 v0.2.1 的保护修复，应从包含本交接文档的 v0.2.1 提交或更新后的主干建分支，并先确认工作区状态。不要移动或删除历史标签，也不要未经核对覆盖 macOS 已验证行为。

## 必须改的：平台层

以下每一项都已在 macOS 上验证过，Windows 上会坏。行号对应 `v0.2.0-macos`。

### A. 平台守卫硬阻断 — 一键配置在 Windows 上完全不可用

`setup.js:468`
```js
if (process.platform !== 'darwin') return { ok: false, code: 'UNSUPPORTED_PLATFORM', reason: '本配置仅支持 macOS' };
```
`runSetupUnlocked` 整个入口直接返回失败，`connector_suite_setup` 和 `connector_suite_wps_setup` 两个工具在 Windows 上什么都做不了。

### B. `resolvePaths()` 全部是 macOS 路径

`setup.js:34-64` 返回的每个路径都是 macOS 专属：

| 字段 | macOS 值 |
|---|---|
| `certBackupRoot` | `~/Library/Application Support/Connector Suite/backups/office-certs` |
| `officeWef[0]` | `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef` |
| `officeWef[1]` | `~/Library/Containers/com.microsoft.Word/Data/Documents/wef` |
| `wpsJsaddons` | `~/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons` |
| `wpsBackupRoot` | `~/Library/Application Support/Connector Suite/backups/wps-jsaddons` |
| `certDir` | `~/.local/share/connector-suite-dsh/certs`（可用 `CONNECTOR_SUITE_DSH_CERT_DIR` 覆盖） |

**注意分隔符敏感的安全检查**（`setup.js:43,46,47,51`）：

```js
const canonical = resolve(realpathSync(ancestor), certDir.slice(ancestor.length).replace(/^\/+/, ''));
if (canonical === canonicalLegacy || canonical.startsWith(`${canonicalLegacy}/`)) throw new Error('拒绝使用旧版 Office Connector 证书目录');
const dedicatedRoot = resolve(realpathSync(dedicatedAncestor), dedicatedPath.slice(dedicatedAncestor.length).replace(/^\/+/, ''));
if (canonical !== join(dedicatedRoot, 'certs')) throw new Error('证书目录必须为本插件专属 certs 目录，不得指向其他路径');
```

这两处硬编码正斜杠。Windows 上 `path.sep` 是 `\`，`resolve`/`join` 产出反斜杠，`.replace(/^\/+/, '')` 匹配不到、`startsWith(\`${canonicalLegacy}/\`)` 永远为 false。**这两处是安全边界**（防止证书目录指向旧版或其他路径），失效等于检查被绕过。改的时候要同时保证 Windows 上这两条守卫真的生效，不只是「不报错」。

### C. 证书信任走 macOS 钥匙串

- `setup.js:216` `trustCert()`：`security add-trusted-cert -d -r trustRoot -k ~/Library/Keychains/login.keychain-db <caCert>`
- `setup.js:129` `inspectCert()`：`security verify-cert -c <cert> -p ssl -s localhost`

Windows 上没有 `security`。后果是 `inspectCert` 把有效证书判成 `untrusted`，`trustCert` 返回 `needsAdmin: true` 并要求用户手工信任。Windows 的信任机制要你自己查证后实现。

### D. 外部命令依赖 — 有两处是静默失败

| 命令 | 位置 | Windows 上缺失的后果 |
|---|---|---|
| `openssl` | `setup.js:105-126`（校验）、`173-176`（生成） | 证书无法生成或校验 |
| `/usr/bin/xmllint` | `setup.js:337` `validWpsXml()` 用绝对路径 spawn | **静默失败**，见下 |

`validWpsXml()` 失败时返回 `false`，不抛错。它是 `inspectSetup`（`setup.js:577`）和 `installWpsAddin`（`setup.js:370`）的前置条件。Windows 上它永远返回 false，于是：
- `inspectSetup` 的 `wps.registered` 永远是 `false`
- `installWpsAddin` 在 `setup.js:370` 就返回 `{ ok: false, reason: 'publish.xml 格式无法识别，未修改' }`

**这个失败不会以异常形式暴露**，面板只会一直显示「未注册」。Windows 上需要一个不依赖 `xmllint` 的 XML 校验，同时保持原有的安全约束：拒绝 DTD / 实体声明（`setup.js:334`），避免读取外部资源。

### E. `clipboard.js` 整体 macOS 专属

- `clipboard.js:9` `const available = process.platform === 'darwin'`
- `clipboard.js:13` `/usr/bin/pbpaste`
- `clipboard.js:22` `/usr/bin/pbcopy`

Windows 上抛 `CLIPBOARD_UNSUPPORTED`。`routes.js:340-347` 的 `/api/clipboard`（GET/POST）走这里，`index.js:49` 在 DSH 端口上登记了它。

### F. 运行态落盘路径

`bindingStore.js:9-11`
```js
const runtimeRoot = process.env.WPS_CONNECTOR_RUNTIME_ROOT || join(homedir(), '.local/share/connector-suite-dsh/runtime');
```
`.local/share` 是 XDG 风格，Windows 上不是惯例位置。`homedir()` 在 Windows 返回 `C:\Users\<name>`，`join` 能正常处理，功能上可用。要不要换到 `%LOCALAPPDATA%` 由你定，但换了要处理 macOS 用户的已有绑定迁移——建议用环境变量覆盖而不是硬改默认值。

### G. 跨平台可用的部分（不要动）

- `codexCatalog.js:42` `join(homedir(), '.codex')` + `CODEX_HOME` 覆盖
- `codexCatalog.js:147` `await import('node:sqlite')`（Node 内置，失败记 diagnostics 不崩）
- `routes.js:713-728` 监听 `127.0.0.1` 的 http/https server
- `client.js` 是浏览器端 bundle（`window.__ModuleLoader__.load`），不涉及平台

### H. 测试覆盖盲区

`test/setup-full-integration.test.mjs:11`
```js
test('full setup uses real OpenSSL and isolated simulated keychain, ...', { skip: process.platform !== 'darwin' }, ...)
```
这个测试在 Windows 上**自动跳过**，不报失败。它是唯一用真实 OpenSSL + 模拟钥匙串跑完整配置链路的集成测试。Windows 上测试全绿不代表证书路径被验证过——需要补一个 Windows 侧的等价集成测试。

## 不能改的：对外契约

这些是加载项和 DSH 之间的协议，改了 macOS 侧和已装用户会坏。

| 契约 | 位置 |
|---|---|
| 固定端口 `40260`(http) / `40261`(https)，监听 `127.0.0.1` | `routes.js:713-728`、`index.js:37,77` |
| Office 清单地址必须是 `https://localhost:40261` | `setup.js:19,255,474`、`assets/office/manifest.xml` |
| Office 加载项 Id `d3b27f09-502e-4677-a0e9-906c2b135de5` | `setup.js:66` |
| Office 清单文件名 `connector-suite-dsh.xml` | `setup.js:67` |
| WPS 加载项名 `connector_suite_dsh_wps_binding_v1`(type=wps) / `connector_suite_dsh_et_binding_v1`(type=et) | `setup.js:320-323` |
| 握手：`/api/handshake` 返回 token，后续带 `x-connector-token` 或 `authorization: Bearer` | `routes.js:72-90,243-244,284` |
| 路由前缀 `/api/connector` | `routes.js:32,111` |
| 面板来源检查 `ADDIN_ORIGIN = 'http://127.0.0.1:3891'` | `routes.js:35,100-105` |
| 版本号单一来源 `PRODUCT_VERSION`（只在 `package.json` 改版本） | `routes.js:39` |
| 面板接口只在 DSH 同源可访问，固定端口上一律 403 | `index.js:82-87` |
| `package.json` 的 `exports` / `files` / `dsh.engines.dsh` | `package.json` |

## 我没验证过的：需要你在 Windows 实机上确认

**不要把下面任何一条当成已知结论。**我没有 Windows 环境，这些是我无法验证的部分，照抄猜测会埋坑。

1. **Office 加载项清单的 sideload 目录**。macOS 用容器内 `Documents/wef`。Windows 的位置需要实机确认——常见说法是 `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`，但版本目录名随 Office 版本变化，不能假设。
2. **WPS Windows 版的加载项注册目录和文件格式**。macOS 用 `jsaddons/publish.xml` + `authaddin.json`。Windows 版是否同构、`publish.xml` 的 schema 是否一致，都要实机确认。如果格式不同，`installWpsAddin`（`setup.js:359-456`）和 `inspectSetup`（`setup.js:567-612`）的解析逻辑要按实际格式重写。
3. **Windows 证书信任的可行命令，以及是否必须提权**。
4. **Windows 上 `openssl` 是否可得**（DSH 运行环境里有没有，还是需要自带）。
5. **Windows 上 Office/WPS 加载项的信任流程**是否与 macOS 一样需要手动点一次。
6. **Windows 上 DSH 的 `homedir()` 和环境变量行为**是否符合预期。

## 验收门槛

### 必过

```bash
node --test
```
使用裸命令并记录实际通过、失败、跳过数量；旧版 107 个测试不是当前数量或 Windows 验收标准。

两个坑：
- `node --test 'test/*.test.mjs' 'test/*.test.js'` 只跑 103 个，会漏掉根目录的 `deepseekCatalog.test.js`（4 个测试）。
- `node --test test/` 在 Node v24.14.0 上报 `Cannot find module '<dir>/test'`，不要用。

### 必补

- Windows 侧的等价集成测试（替代被跳过的 `setup-full-integration.test.mjs`），覆盖真实证书生成 + 信任 + 清单写入 + WPS 注册的完整链路。
- 补完后运行当前完整 macOS 回归，记录实际总数和跳过数，不以历史 107 作为固定总数。

### 实机验证（不做完不算完成）

装插件 → 一键配置 → WPS 打开加载项 → Office 打开加载项 → 绑定文档 → 读写 → 回读核对。

## 回交接

在 `windows` 分支开发，完成后向 `main` 提 PR。PR 描述里写清：

1. 改了哪些平台层（对照上面 A–H 逐条）
2. macOS 侧当前完整回归结果（贴命令输出及通过、失败、跳过数）
3. Windows 实机验证覆盖了哪些环节、哪些还没验证
4. 上面「我没验证过的」6 条各自的实机结论

如果某条契约非改不可，在 PR 里单独说明理由和影响范围，不要顺手改掉。
