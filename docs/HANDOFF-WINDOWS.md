# Windows 适配交接

给在 Windows 上做适配的 agent。**动手前先读完这份文档**，它记录了哪些代码是 macOS 专属、哪些是对外契约不能动、以及哪些事我没验证过需要你自己在实机上确认。

## 起点

| 项 | 值 |
|---|---|
| macOS 已验证基线 | tag `v0.2.0-macos`（提交 `11afbb6`） |
| 仓库 | `https://github.com/zer0-lyz/connector-suite-dsh.git`（私有） |
| 包 | `@local/connector-suite-dsh` v0.2.0，ESM，无第三方依赖 |
| 运行时 | Node ≥ 20（开发机实测 v24.14.0），DSH ≥ 0.2.0 |
| 测试基线 | `node --test` → 107 通过 / 0 失败 |

macOS 侧已完成实机验证：装插件 → 一键配置 → WPS/Office 打开加载项 → 绑定文档 → 读写回读。

## 分支约定

- `main` — 集成主干，macOS 已验证。不要在这里直接改 macOS 已验证的行为。
- `windows` — 你在这里开发，从 `v0.2.0-macos` 拉出。
- 平台差异走平台分支隔离。适配完成后向 `main` 提 PR。
- `v0.2.0-macos` 是只读基线标签，不要移动或删除。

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
**用裸命令，期望 107 通过 / 0 失败。**

两个坑：
- `node --test 'test/*.test.mjs' 'test/*.test.js'` 只跑 103 个，会漏掉根目录的 `deepseekCatalog.test.js`（4 个测试）。
- `node --test test/` 在 Node v24.14.0 上报 `Cannot find module '<dir>/test'`，不要用。

### 必补

- Windows 侧的等价集成测试（替代被跳过的 `setup-full-integration.test.mjs`），覆盖真实证书生成 + 信任 + 清单写入 + WPS 注册的完整链路。
- 补完后 macOS 侧回归必须仍然 107 全绿。

### 实机验证（不做完不算完成）

装插件 → 一键配置 → WPS 打开加载项 → Office 打开加载项 → 绑定文档 → 读写 → 回读核对。

## 回交接

在 `windows` 分支开发，完成后向 `main` 提 PR。PR 描述里写清：

1. 改了哪些平台层（对照上面 A–H 逐条）
2. macOS 侧回归是否仍 107 全绿（贴命令输出）
3. Windows 实机验证覆盖了哪些环节、哪些还没验证
4. 上面「我没验证过的」6 条各自的实机结论

如果某条契约非改不可，在 PR 里单独说明理由和影响范围，不要顺手改掉。
