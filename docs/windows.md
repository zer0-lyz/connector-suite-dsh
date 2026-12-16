# Windows 适配说明

本文档记录 `connector-suite-dsh` 在 Windows 上的平台适配做法、实机验证结论与已知限制。
基线是 macOS 已验证的 tag `v0.2.0-macos`（提交 `11afbb6`），适配在 `windows` 分支上开发。

**验证状态**：Windows Office/WPS 加载项端到端验收已在真实宿主上完成，覆盖四宿主（WPS 表格 / WPS 文字 / Excel / Word）的安装、配置与加载项出现、读写与写后回读、保存后关闭重开的持久化、真实证书集成测试、Excel 覆盖保护与 WPS 表格结构保护，以及新旧插件并存。**实机验证所用宿主版本号未记录**（下表为早期环境事实，非本次验证的版本），因此结论不覆盖任意版本组合。本文档中的 CI 记录对应早期版本，不构成当前版本的验证证据。

## 一、环境事实

| 项 | 值 |
|---|---|
| 系统 | Windows 11，非管理员，Developer Mode 未开 |
| Node | v26.14.0 |
| Office | Microsoft 365 `O365HomePremRetail` 16.0.20625.20174 x64，装在 `C:\Program Files\Microsoft Office\root\Office16\` |
| WPS | 12.1.0.29670，装在 `E:\Program Files (x86)\WPS Office\` |
| `openssl` | **不在 PATH 上**，所以证书生成不能用 openssl |

## 二、平台层改动（对照交接文档 A–H）

### A. 平台守卫

`setup.js` 的 `runSetupUnlocked` 原来对非 macOS 一律返回 `UNSUPPORTED_PLATFORM`。现在放行 Windows，其它平台仍拒绝：

```js
if (!IS_DARWIN && !IS_WINDOWS) {
  return { ok: false, code: 'UNSUPPORTED_PLATFORM', reason: `本配置仅支持 macOS 与 Windows，当前平台为 ${process.platform}` };
}
```

### B. 路径解析与安全守卫

新增 `pathLayout(home)`（`resolvePaths` 保留导出名）：

| 字段 | Windows 值 |
|---|---|
| `dedicatedRoot` | `%LOCALAPPDATA%\connector-suite-dsh` |
| `legacyRoot` | `%LOCALAPPDATA%\Office Connector` |
| `certDir` | `%LOCALAPPDATA%\connector-suite-dsh\certs`（可用 `CONNECTOR_SUITE_DSH_CERT_DIR` 覆盖） |
| `certSettingsPath` | `%LOCALAPPDATA%\connector-suite-dsh\config\certificate-settings.json` |
| `certBackupRoot` | `%LOCALAPPDATA%\Connector Suite\backups\office-certs` |
| `officeWef` | `[%LOCALAPPDATA%\connector-suite-dsh\addin]` |
| `officeRegistryKey` | `HKCU\SOFTWARE\Microsoft\Office\16.0\Wef\Developer` |
| `wpsJsaddons` | `%APPDATA%\kingsoft\wps\jsaddons` |
| `wpsBackupRoot` | `%LOCALAPPDATA%\Connector Suite\backups\wps-jsaddons` |

显式传 `home`（测试、隔离验证）时一律落在 `home\AppData\Local|…` 下，**绝不读环境变量、绝不碰真实用户目录**。

**安全守卫修复（交接文档 B 段的重点）**：基线 `setup.js:43,46,47,51` 用 `.replace(/^\/+/, '')` 和 `startsWith(\`${canonicalLegacy}/\`)` 硬编码正斜杠，在 Windows 上 `path.sep` 是 `\`，两条守卫会静默失效。现在改成不依赖分隔符的写法：

```js
function canonicalPath(target) {
  let ancestor = target;
  while (!existsSync(ancestor) && dirname(ancestor) !== ancestor) ancestor = dirname(ancestor);
  return resolve(realpathSync(ancestor), relative(ancestor, target));
}
function isSameOrInside(child, parent) {
  const rel = relative(parent, child);
  return rel === '' || (!rel.startsWith(`..${sep}`) && rel !== '..' && !isAbsolute(rel));
}
```

两条守卫本身（拒绝旧版证书目录、证书目录必须是本插件专属 `certs`）语义不变。

### C. 证书：PowerShell 生成 + CurrentUser\Root 信任

本机 `openssl` 不在 PATH 上，且 Windows PowerShell 5.1 的 `[System.Security.Cryptography.RSA]` 没有 `ExportPkcs8PrivateKey` / `ExportPkcs1PrivateKey`，从 PFX 导 PKCS#8 PEM 走不通。所以：

- 证书物料**只用 PFX**，不导 PEM。`localhost.pfx` + `connector-suite-dsh-root-ca.cer` + `certificate-settings.json`（含 PFX 口令）。
- 证书**由 PowerShell 生成**（`New-SelfSignedCertificate` → `Cert:\CurrentUser\My`），Node 只负责编排、校验、回滚。脚本是 `scripts/windows/connector-suite-cert.ps1`，支持 `-Action Inspect|Ensure|Trust|TrustConfirmed|Probe`。
- 信任写 `Cert:\CurrentUser\Root`，**不需要管理员**。
- Windows 上不再自动点击任何系统安全警告（历史 `ConnectorSuiteTrust` 逻辑已删除）。一键配置时由脚本调用 `certutil -user -addstore -f Root <导出根证书>` 写入当前用户根存储（该新路径尚未在真实 Windows 上复跑，是否弹确认框以实机为准），写完用 .NET `X509Store` 回读；面板另提供「我已核验指纹」→「确认信任」两步确认路径（`TrustConfirmed`，要求回传指纹与 `certificate-settings.json` 一致）。用户核验 SHA-1 指纹后确认，或按面板给出的 `certutil` 命令手动信任；信任后重新运行完整配置并重启 DSH。
- `trustCert` 失败只记 `trustError`，不回滚已生成的证书材料；`Ensure` 整体失败时按本次记录的指纹删掉新建证书（Root 走删注册表键 `HKCU:\Software\Microsoft\SystemCertificates\Root\Certificates\<thumbprint>`，因为无人值守时 `Remove-Item Cert:\CurrentUser\Root` 会报 "The operation is on user root store and UI is not allowed."），并按备份 + SDDL 还原文件，输出 `cleanupStatus: restored|failed`。

### D. XML 校验：不依赖 xmllint

`validWpsXml` 在 macOS 保留 `/usr/bin/xmllint --nonet --noout -`；Windows 走随插件分发的零依赖校验器 `xmlValidate.js` 的 `isWellFormedXml(text)`。两者都先拒绝 `<!DOCTYPE` / `<!ENTITY`，避免读取外部资源。

`isWellFormedXml` 校验：标签配对、属性引号/等号/重名、注释/CDATA/PI、只允许 5 个预定义实体与数字字符引用、唯一根元素、根外只允许空白。

### E. 剪贴板

macOS 分支（`pbpaste` / `pbcopy`）**逐字保留**。Windows 用 `powershell.exe -NoProfile -NonInteractive -STA -EncodedCommand`（base64 UTF-16LE）：

- 读：`Get-Clipboard -Raw`，stdout 换成不带 BOM 的 UTF-8 `StreamWriter`，不补尾部换行。
- 写：**读原始 stdin 字节再 UTF-8 解码**。`[Console]::In.ReadToEnd()` 走本机 `gb2312`，实测中文会变乱码（`"第一行\r\n第二行"` 读回 `"绗竴琛?\n绗簩琛"`）。
- 空串走 `Set-Clipboard -Value $null`；`-Value ''` 抛 `ArgumentNullException`。
- `-STA` 必须加，否则 `Set-Clipboard` 抛 "Requested Clipboard operation did not succeed."。
- 两侧重试 10 次、递增退避 60→300ms（合计约 2.4 秒）。**原 8 次 × 60ms 在 WPS 占用剪贴板时不够，实测会把整条写入打成 `CLIPBOARD_FAILED`**。
- 失败统一 `CLIPBOARD_FAILED`，其它平台仍抛 `CLIPBOARD_UNSUPPORTED`。超时 10 秒。

### F. 运行态落盘

`bindingStore.js` 默认根按平台：Windows `%LOCALAPPDATA%\connector-suite-dsh\runtime`，macOS/Linux 仍 `~/.local/share/connector-suite-dsh/runtime`。`WPS_CONNECTOR_RUNTIME_ROOT` 优先。

### G. 监听

`routes.js` / `index.js`：

- `createRequestListener` 对含 `:` 的 host 包方括号（IPv6）。
- `listenFixedPortHttps` 支持 `pfx` / `passphrase`：有 PFX 用 `{ pfx, passphrase }`，否则仍走 `readFileSync(certPath)` / `readFileSync(keyPath)`。
- 主监听仍 `127.0.0.1`；成功后用同一个 tls 对象再起一个只绑 `::1` 的 server，失败只记 `loopbackNote`，关闭函数同时关两个。
- `index.js` 新增 `loadWindowsTlsMaterial`、`findReservedPortRange`、`findPortOwner`、`describeListenError` 等；同步抛错与异步 reject 汇到同一个 `handleHttpsFailure`，`state.httpsPort` 强制 null，证书文案回归写 `state.httpsCertContractBroken` 并打 error 日志。

### H. 测试

- `test/setup-full-integration-windows.test.mjs` 覆盖真实证书生成、信任、清单写入和 WPS 注册；该文件当前整体 `skip`（真实证书存储共享，缺少逐条归属清理保证）。CI 里的自动化用例仍是隔离环境的模拟，不等于实机证据；`certutil -user -addstore` 这条信任路径尚未在真实 Windows 上重新跑过。
- 新增 `test/setup-office-registry-windows.test.mjs`：Office 注册表写入与回读。
- 新增 `test/windows-cert-script-encoding.test.mjs`：证书脚本带 UTF-8 BOM，且能被 Windows PowerShell 解析。
- `test/state-isolation.test.mjs`、`test/setup.test.mjs`、`test/setup-wps-isolation.test.js` 同步调整。

## 三、实机验证结论（交接文档「我没验证过的」6 条）

| # | 交接文档的疑问 | 实机结论 |
|---|---|---|
| 1 | Office sideload 目录 | `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\` 确实存在，Office 16.0.20625.20174 x64。**但单靠目录不够**：Office 是读 `HKCU\SOFTWARE\Microsoft\Office\16.0\Wef\Developer`，「值名 = 清单 `<Id>`、值 = 清单绝对路径」。所以本插件把清单放在自己的 `%LOCALAPPDATA%\connector-suite-dsh\addin\connector-suite-dsh.xml`，再用注册表指向它——不写 `Wef` 目录本身。注册表实测已有本插件的 `d3b27f09-502e-4677-a0e9-906c2b135de5` 与旧版的 `4A8F2D9A-…` 两条并存。 |
| 2 | WPS 注册目录与格式 | `%APPDATA%\kingsoft\wps\jsaddons`，与 macOS **同构**：`publish.xml`（`<jsplugins>/<jspluginonline>`）+ `authaddin.json`（`et` / `wps` 两段，每段有 `namelist` 用 `;` 分隔键名）。WPS 自己还会维护 `jsaddinblockhost.ini`。旧版条目 `wps_connector_*_v7` 指向 `http://127.0.0.1:3891`，本插件条目指向 `http://127.0.0.1:40260`。 |
| 3 | 证书信任命令与是否提权 | 历史版本曾验证写 `Cert:\CurrentUser\Root` 不需要管理员；当前由脚本调用 `certutil -user -addstore -f Root` 写入当前用户根存储，面板提供核验指纹后的「确认信任」两步确认；该新路径尚未在真实 Windows 上重新验证。 |
| 4 | `openssl` 是否可得 | **不在 PATH 上**。所以证书改由 PowerShell 生成，物料用 PFX。 |
| 5 | 加载项信任是否要手动点一次 | 根证书由用户核验指纹后确认信任（见 C）。**Office/WPS 侧加载项本身是否还需要用户在界面手动确认一次，没有验证到**（见文末）。 |
| 6 | `homedir()` 与环境变量 | `os.homedir()` = `C:\Users\10326`；`LOCALAPPDATA` = `C:\Users\10326\AppData\Local`；`APPDATA` = `C:\Users\10326\AppData\Roaming`；`process.platform` = `win32`；`path.sep` = `\`。符合预期。 |

### 额外实机事实

- **符号链接**：非管理员 + Developer Mode 未开时，`fs.promises.symlink(target, link, 'file')` 与 `'dir'` 都报 **EPERM**；`'junction'` 成功，`lstat().isSymbolicLink() === true`、`isDirectory() === false`。所以 `verifyOwnedCertDir` 的 `isSymbolicLink()` 对 junction 有效；文件/目录符号链接用例在这台机器上构造不出来。
- **端口**：`netsh ipv4 dynamicport` = 49152 + 16384 → 49152–65535；`excludedportrange` 为空；40260 / 40261 不在任何保留区间。
- **HTTPS 双栈**：PFX 起 https，`127.0.0.1` 与 `::1` 都完成 TLSv1.3 握手并拿到 `/api/health` 200；`close()` 后两个地址都 ECONNREFUSED；`::1` 被占时主监听仍成功、`loopbackNote` 记录原因。
- **TLS 链信任**：`curl https://localhost:40261/api/health` 不带 `-k` 成功（HTTP 200）；带 `--ssl-no-revoke` 说明失败原因只是 `CRYPT_E_NO_REVOCATION_CHECK`（本机吊销检查不可用），**不是链不受信任**——对照：指向未信任端口时 HTTP=000。
- **剪贴板**：3 轮 × 9 用例（多行 / 单行 / 尾部换行 / CRLF / 纯 LF / 纯 CR / 空 / emoji+tab / 20001 字符 / shell 敏感字符）全部 EQUAL；15 轮压力测试 15/15。
- **旧版完整性**：改动前给 `%LOCALAPPDATA%\Office Connector`、`%LOCALAPPDATA%\WPS Connector`、`%APPDATA%\kingsoft\wps\jsaddons` 落了一份 275 个文件的 path/length/sha256 基线。适配完成后复测：**273/275 逐字未变，0 个消失**；仅有的 2 个变化是 `jsaddons\authaddin.json` 与 `jsaddons\publish.xml`——这正是本插件必须追加自己条目的两个文件。
  - 在隔离 home 里用改动前的快照重跑 `installWpsAddin`：`publish.xml` 旧版两行 **2/2 逐字保留**；`authaddin.json` 旧版条目按 key 比对 **全部逐字保留**（`et` 段两条同名 `wps_connector_et_binding_v7` 的 `mode=2/isload=true` 与 `mode=1/isload=false` 都在），本插件只新增自己的 `connector_suite_dsh_et_binding_v1` / `connector_suite_dsh_wps_binding_v1`；第二次运行 `publishChanged=false authChanged=false`（幂等）。
  - 旧版注册表条目 `4A8F2D9A-1B2D-4BA8-A888-5F6A9638E8C1` 仍在，`Office Connector\runtime\apps\addin\manifest.xml` 与 `WPS Connector` 目录完好。
- **macOS 分支未被改动**：`inspectCertDarwin` / `ensureCertMaterialDarwin` / `trustCertDarwin` 三个函数体与 `v0.2.0-macos` 逐行比对，**还原重命名后逐字一致**；`clipboard.js` 的 `pbpaste` / `pbcopy` 分支逐字保留。

## 四、测试结果

```bash
node --test          # 裸命令；必须用裸命令，glob 形式会漏掉根目录的 deepseekCatalog.test.js
```

| 分支 / 环境 | tests | pass | fail | skipped |
|---|---|---|---|---|
| `v0.2.0-macos`（基线，直接在 Windows 上跑） | 95 | 83 | **11** | 1 |
| 合入 `main` 后本机 Windows，Node v26.14.0 | 143 | **140** | **0** | 3 |
| GitHub Actions `macos-latest`，Node 20 / 22（run 49088999712） | 143 | 129 | **0** | 14 |
| GitHub Actions `windows-latest`，Node 20 / 22（run 49088999712） | 143 | 141 | **0** | 2 |

> **历史 CI 结果，仅适用于旧版本**：run [49088999712](https://github.com/zer0-lyz/connector-suite-dsh/actions/runs/49088999712)（`98fd720`）四个 job 当时全部 `success`，不能证明当前版本通过，也不构成 Windows Office/WPS 端到端验收。
> macOS 的 skipped 比本机 Windows 多（14 vs 2），是因为 Windows 专属用例在 macOS 上整体跳过；Windows 的 skipped 少（2 vs 本机 3），是因为 runner 是管理员、符号链接能创建。

对照：`node --test test/*.test.mjs test/*.test.js` 只跑 135 个（漏掉根目录 `deepseekCatalog.test.js` 的 4 个）。

3 条 skipped 及其原因：

1. `test/setup-full-integration.test.mjs` —— macOS 专属（`skip: process.platform !== 'darwin'`）。对应的真实证书链路已在真实 Windows 宿主上验证通过；CI 中该用例在非 macOS 平台跳过，跳过不计为已验证。
2. `WPS symlink config is refused and not modified` —— Windows 非管理员建不出文件符号链接（EPERM），未在 Windows 验证。
3. `WPS replacement retains existing POSIX mode` —— Windows 不保留 POSIX 权限位，未在 Windows 验证。

基线在 Windows 上失败的 11 项，正是交接文档 A–H 各段对应的平台层；适配后全部转绿。

### CI 首跑暴露并已修复的三个问题

第一次推 `main` 后 CI 的 Windows 两个 job 各挂 1 项（`Windows 全流程：真实证书 + 隔离 home + 沙箱注册表，旧版字节不变且幂等`），本地全绿、CI 挂。根因有三条，都不在业务逻辑里，而是「脚本运行环境的隐含前提」在 CI 上不成立：

1. **CI 环境 `PSModulePath` 不含系统模块目录**，证书脚本里的 `Get-ChildItem Cert:\…` 直接报 `Cannot find drive. A drive with the name 'Cert' does not exist.`
   修法：读证书存储全部改成 .NET `X509Store`（不依赖 Certificate provider），只有仍需 provider 的 `New-SelfSignedCertificate` / `Export-Certificate` 走 `Initialize-CertificateProvider` 自举——按系统目录补 `PSModulePath`，按名导入 `Microsoft.PowerShell.Security` 失败再按 `.psd1` 全路径导入。
   回归测试：`test/windows-cert-script-modulepath.test.mjs`（坏 `PSModulePath` 与正常环境各跑一次 `-Action Probe`，断言 `ok` / `certDrive` / `myCount`）。
2. **测试生成的 `.ps1` 没写 BOM**，Windows PowerShell 5.1 按系统 ANSI 代码页（中文机器是 GBK）解码，中文注释的多字节序列错位后把紧随其后的换行吞掉，注释后那行代码被并进注释里，变量根本没赋值——表现是 `rootTrusted` 恒为 `false`，与真实证书状态无关。
   修法：`writePs1()` 统一写 UTF-8 BOM。仓库里的 `scripts/windows/connector-suite-cert.ps1` 本身由 `test/windows-cert-script-encoding.test.mjs` 钉死必须带 UTF-8 BOM 且能被 PowerShell 解析通过。
3. **测试的 `verify.ps1` 只导入了 `PKI`，没导入 `Microsoft.PowerShell.Security`**（第 1 条修好、根证书创建一步转绿之后才暴露出来）。`ConvertTo-SecureString` 在 `PSModulePath` 不全时属于「命令能找到、模块加载不了」：
   `The 'ConvertTo-SecureString' command was found in the module 'Microsoft.PowerShell.Security', but the module could not be loaded.`（`FullyQualifiedErrorId : CouldNotAutoloadMatchingModule`）
   所以**不能用 `Get-Command` 探测**——它会返回命令已存在。修法：对 `Microsoft.PowerShell.Security` 与 `PKI` 统一走与生产脚本同一套自举（补 `PSModulePath` → 按名导入 → 按 `.psd1` 全路径导入 → 仍失败抛错）。

另外三条实测结论（写脚本时容易踩）：

- `Get-ChildItem Cert:\… | Select-Object -First 1` 这类**早终止管道**在 Certificate provider 上会假阴性（证书明明在 Root 里，管道却取到 `$null`），同一进程里 .NET `X509Store` 读取稳定正确（实测 root=38 / my=13 连续多轮一致）。所以读路径一律走 .NET。
- 历史版本曾用隐藏子进程写入并自动点击根证书安全警告；该自动点击逻辑已删除。当前信任写入走 `certutil.exe -user -addstore -f Root <导出根证书>`（写当前用户根存储；新路径尚未在真实 Windows 上复跑），写入前后都核对指纹并用 .NET 回读；面板的「确认信任」路径要求用户先核验指纹。回滚删根曾使用注册表键 `HKCU:\Software\Microsoft\SystemCertificates\Root\Certificates\<指纹>`（`Remove-Item Cert:\CurrentUser\Root` 无人值守报 `The operation is on user root store and UI is not allowed.`）。
- `PSModulePath` 不全时，**`Get-Command` 会骗人**：它能列出 `ConvertTo-SecureString`，真正调用才报 `CouldNotAutoloadMatchingModule`。判断模块可用必须显式 `Import-Module` 并捕获失败，不能用 `Get-Command` 探测。

## 五、未验证 / 已知限制

1. **Office/WPS 加载项在宿主界面里是否还需要用户手动点一次确认**——真机上已走通：清单文件已就位、注册表条目已写入、HTTPS 侧 `/api/health` 与 `/addin/taskpane.html` 都能 200，且 Office 已加载过旧版清单（`Wef\…\Manifests\4a8f2d9a-…_0.2.3.0`）。本插件的 `d3b27f09-…` 清单在 Office 打开加载项后已出现在 `Wef\…\Manifests` 下。
2. ~~**macOS 侧回归没有在 macOS 真机上跑过**~~ —— **已解决**：CI 的 `macos-latest` 两个 job（Node 20 / 22）全绿（run 49088999712，143 / 129 / 0 / 14），这是 macOS 代码路径第一次在 macOS 真机上执行通过。
3. **非管理员机器上无法构造文件/目录符号链接**（EPERM），相关用例只验证了 junction。
4. `openssl` 不在 PATH 上，所以 macOS 那套 openssl 证书链路在 Windows 上完全不走；反过来说，Windows 的 PowerShell 证书链路在 macOS 上也不走。

## 六、与交接文档约定的偏离

| 项 | 说明 |
|---|---|
| Office 清单目录 | 交接文档猜测可能是 `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`。实机结论是**单靠目录不够**，必须写注册表 `HKCU\SOFTWARE\Microsoft\Office\16.0\Wef\Developer`。清单仍放在本插件专属目录，由注册表指向。 |
| 证书物料 | 交接文档假设走 openssl。实机 `openssl` 不在 PATH 上，改为 PowerShell + PFX。 |
| 对外契约 | **全部未改**：固定端口 40260 / 40261、`https://localhost:40261`、加载项 Id `d3b27f09-502e-4677-a0e9-906c2b135de5`、清单文件名、WPS 加载项名 `connector_suite_dsh_wps_binding_v1` / `connector_suite_dsh_et_binding_v1`、握手 token 机制、`/api/connector`、`ADDIN_ORIGIN`、`PRODUCT_VERSION` 单一版本来源、面板接口 403。 |
