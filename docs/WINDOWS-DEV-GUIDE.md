# Windows 开发注意事项与操作规范（给 macOS 侧开发 agent）

这份文档是**反向交接**：Windows 适配已经落地在 `main`（由 Windows 侧 agent 完成），这里告诉在 macOS 上继续开发的人，哪些地方是 Windows 专属、哪些改动会把 Windows 弄坏、以及在这台机器上验证过什么、没验证过什么。

配套文档：`docs/windows.md`（Windows 适配的实现说明与实机结论）、`docs/HANDOFF-WINDOWS.md`（最初的 macOS → Windows 交接，含对外契约表）。**契约以 `HANDOFF-WINDOWS.md` 的「不能改的：对外契约」为准，那张表在 Windows 适配中一条都没动。**

## 一、先记住三条硬规矩

1. **不要用 `path.sep` 假设、也不要切片拼路径。** 路径祖先关系一律用 `path.relative()` 判断（`setup.js` 的 `canonicalPath` / `isSameOrInside` / `samePath`）。这两条是**安全边界**——它们负责拒绝"证书目录指向旧版 Office Connector"和"证书目录不是本插件专属 certs"。原来 macOS 版本用 `certDir.slice(ancestor.length).replace(/^\/+/, '')` 和 `startsWith(legacy + '/')`，在 Windows 上 `\r` 分隔符匹配不到，检查等于被绕过；已经改成 `relative()`，**改回去等于把 Windows 的证书目录校验关掉**。
2. **不要碰旧版目录。** `%LOCALAPPDATA%\Office Connector\`、`%LOCALAPPDATA%\WPS Connector\`、`%APPDATA%\kingsoft\wps\jsaddons\` 里的旧版条目。WPS 的 `publish.xml` / `authaddin.json` 是**共享宿主文件**，只能追加本插件自己的条目，旧条目逐字保留；`authaddin.json` 里被 WPS 自己提升过的条目（`isload:true` / `mode:2` / 带 md5）**原样保留**，重写成种子等于把用户已确认的加载状态抹掉。
3. **不要在测试里碰真实的用户目录和真实的注册表。** 显式传 `home` 时：`pathLayout(home)` 一律落 `home\AppData\Local|…`（**不读** `LOCALAPPDATA`/`APPDATA` 环境变量），注册表改用按 home 派生的沙箱键 `HKCU:\SOFTWARE\ConnectorSuiteDSH\Sandbox\<sha256(home)[:16]>`，收尾用 `pruneOfficeRegistrySandbox(home)`。真实键 `HKCU\SOFTWARE\Microsoft\Office\16.0\Wef\Developer` 只读不写——测试写进去的值会在用户的 Office 里变成一条悬空注册。

## 二、平台分派在哪里

| 关注点 | macOS | Windows | 分派点 |
|---|---|---|---|
| 入口守卫 | 允许 | 允许 | `setup.js` `runSetupUnlocked`（`!IS_DARWIN && !IS_WINDOWS` 才拒绝） |
| 证书物料 | `localhost.pem` / `localhost-key.pem` / `office-connector-rootCA*.pem` | `localhost.pfx` + `connector-suite-dsh-root-ca.cer`（**不导 PEM**） | `rootCertFileName()`、`WINDOWS_CERT_FILES` |
| 证书生成 | `openssl` | PowerShell 脚本 `scripts/windows/connector-suite-cert.ps1` | `inspectCert` / `ensureCertMaterial` / `trustCert` |
| 证书信任 | `security add-trusted-cert`（登录钥匙串） | `Cert:\CurrentUser\Root`（**不需要管理员**） | `trustCertDarwin` / `trustCertWindows` |
| Office 清单 | 容器内 `Documents/wef`（Excel + Word 两个目录） | 本插件专属 `addin\` 目录 **+ 注册表** `HKCU\…\Wef\Developer` | `pathLayout().officeWef` / `officeRegistryKey`、`installOfficeManifest` |
| WPS 注册 | `…/.kingsoft/wps/jsaddons` | `%APPDATA%\kingsoft\wps\jsaddons`（**同构**） | `pathLayout().wpsJsaddons` |
| XML 校验 | `/usr/bin/xmllint --nonet --noout -` | 零依赖 `xmlValidate.js` 的 `isWellFormedXml()` | `validWpsXml()` |
| 剪贴板 | `/usr/bin/pbpaste` / `pbcopy` | `powershell.exe` + `Get-Clipboard` / `Set-Clipboard` | `clipboard.js` |
| 运行态落盘 | `~/.local/share/connector-suite-dsh/runtime` | `%LOCALAPPDATA%\connector-suite-dsh\runtime` | `bindingStore.js` `defaultRuntimeRoot()` |
| HTTPS 证书加载 | `readFileSync(certPath)` / `readFileSync(keyPath)` | `{ pfx, passphrase }`（来自 `certificate-settings.json`） | `index.js` `loadWindowsTlsMaterial` |

`IS_WINDOWS` / `IS_DARWIN` 在 `setup.js` 顶部、`index.js` 顶部、`clipboard.js` 里各有一份。**新增平台分支时优先加在已有的分派函数里，不要复制第二套 `process.platform` 判断。**

## 三、Windows 上踩过的坑（改相关代码前必读）

### PowerShell

- **证书脚本必须带 UTF-8 BOM。** Windows PowerShell 5.1 用 `-File` 跑脚本时按 ANSI(GBK) 解码；脚本里有中文却没有 BOM，会把多字节序列解成乱码，其中碰巧出现的引号会让整份脚本解析失败，报出来的是「无法调用 Windows 证书脚本：…意外的标记 '}'」而不是任何业务错误。`test/windows-cert-script-encoding.test.mjs` 把 BOM 和「PowerShell 能解析」两条都钉死了，**用编辑工具重写这个 .ps1 时注意别把 BOM 抹掉**（实测本机前 3 字节为 `239,187,191`）。
- **PowerShell 不认反斜杠转义双引号。** 脚本里写 `"{\"ok\":true}"` 会解析失败，于是「回滚」「收尾清理」变成"发了命令但什么都没做"，而且没人发现。JSON 一律用单引号包（`PS_OK_LINE`），并且**回滚/清理之后必须用独立进程回读注册表来断言，不信返回值**（`test/setup-office-registry-windows.test.mjs` 每条都这么做）。
- **往 `Cert:\CurrentUser\Root` 写证书会弹"安全警告"。** 同进程内做（`X509Store.Add` 或 `Import-Certificate`）会把整条配置流程挂死；历史实现曾用隐藏子进程 + `ConnectorSuiteTrust` 自动点"是"，该逻辑已删除（`test/windows-cert-script-consent.test.mjs` 禁止恢复）。当前实现：脚本调用 `certutil.exe -user -addstore -f Root <rootCerPath>`（只写当前用户存储；新路径尚未在真实 Windows 上复跑，是否弹确认框以实机为准），写入前后核对指纹并用 .NET `X509Store` 回读；面板的「我已核验指纹」→「确认信任」路径额外要求调用方回传与 `certificate-settings.json` 一致的 SHA-1 指纹。
- **`Remove-Item Cert:\CurrentUser\Root\<tp>` 在无人值守下会报** `The operation is on user root store and UI is not allowed.`。回滚改为直接删注册表键 `HKCU:\Software\Microsoft\SystemCertificates\Root\Certificates\<tp>`（真机实测有效）。**清理证书只能按指纹差集删，绝不能按 Subject 删**——会误删旧版 Office Connector 的证书。
- **PS 5.1 的 `[System.Security.Cryptography.RSA]` 没有 `ExportPkcs8PrivateKey` / `ExportPkcs1PrivateKey`**，从 PFX 导 PKCS#8 PEM 走不通。这就是证书物料只用 PFX 的原因。
- **脚本永远 `exit 0`，结果走 stdout 的 base64(JSON)**，避免控制台代码页把中文路径弄成乱码。调用侧取最后一行非空输出再 base64 解码。

### 剪贴板（`clipboard.js`）

- 写：必须**读原始 stdin 字节再 UTF-8 解码**。`[Console]::In.ReadToEnd()` 走 `[Console]::InputEncoding`（本机 gb2312），实测 `"第一行\r\n第二行"` 读回 `"绗竴琛?\n绗簩琛"`。
- 读：先把 stdout 换成**不带 BOM 的 UTF-8 StreamWriter** 再写，否则 PowerShell 按本地代码页编码、还会在末尾补换行。
- **空串必须走 `Set-Clipboard -Value $null`**（清空剪贴板）；`-Value ''` 抛 `ArgumentNullException`。
- **必须加 `-STA`**，否则 `Set-Clipboard` 抛 `Requested Clipboard operation did not succeed.`。
- 剪贴板被别的进程占用时抛 `ExternalException`。重试 10 次递增退避 60→300ms（约 2.4 秒，仍远小于 10 秒超时）——**这是真机踩出来的**：WPS 占着剪贴板时原来 8×60ms（约 0.5 秒）不够，会把整条写入打成 `CLIPBOARD_FAILED`。
- 失败统一 `CLIPBOARD_FAILED`；只有非 macOS/非 Windows 才抛 `CLIPBOARD_UNSUPPORTED`。

### 路径与文件系统

- **非管理员 + Developer Mode 未开时，`fs.promises.symlink(..., 'file'|'dir')` 报 EPERM**；`'junction'` 成功，且 `lstat().isSymbolicLink() === true`、`isDirectory() === false`。所以 `verifyOwnedCertDir` 的 `isSymbolicLink()` 对 junction 有效，但**文件/目录符号链接用例在这类机器上构造不出来**（相关测试在 Windows 上 skip 并注明未验证）。
- **`chmod` 在 Windows 上不保留 POSIX 权限位**（实测 `chmod 0o600` 后 mode 是 `666`）。依赖权限位的断言在 Windows 上无法验证。
- **Windows 上 `rename` 覆盖已存在文件可行**（真机实测），但目标被 Office/WPS 占用时会 `EBUSY`/`EPERM`/`EACCES`，所以 `replaceFile()` 在 Windows 上对这三种错误重试 5 次（200ms 递增），仍失败报「目标文件被其他程序占用」。macOS 保持一次 `rename` 的原行为。
- `path.win32.relative` 是**大小写不敏感**的（`C:\Users\Me\a` → `C:\users\me\A\b` 返回 `b`），`path.posix.relative` 敏感。不要手写大小写归一化。

### 监听与端口

- 主监听仍是 `127.0.0.1`；成功后用同一个 tls 对象再起一个**只绑 `::1`** 的 server，失败只记 `loopbackNote`，关闭函数同时关两个。`createRequestListener` 对含 `:` 的 host 包方括号。
- `describeListenError` 只在 Windows 上加料：命中 Windows 端口保留区间（`netsh int ipv4 show dynamicport` / `excludedportrange`）或查到占用进程时给出可执行的解决办法；macOS 原样返回。
- 证书缺失文案必须继续命中 `setupTool.js` 的 `/ENOENT|no such file|证书.*缺失/i`（`CERT_MISSING_PATTERN`），否则「一键配置后重启」会被拒。`loadWindowsTlsMaterial` 失败时带 `certMissing: true` 标记，避免把端口占用误判成证书问题。

## 四、测试与 CI

```bash
node --test          # 裸命令，Windows / macOS 都用这个
```

- **必须用裸命令。** `node --test test/*.test.mjs test/*.test.js` 会漏掉根目录的 `deepseekCatalog.test.js`（4 个测试）——实测裸命令 139 个、glob 形式 135 个。
- **不要用 `node --test test/`**，Node v24 上报 `Cannot find module '<dir>/test'`。
- 本机实测（Windows 11，非管理员，Node v26.14.0 与 v24.15.0 各跑一遍，数字一致）：**tests 139 / pass 136 / fail 0 / skipped 3**，耗时约 155–165 秒。
- 3 条 skipped 及其原因：
  1. `setup-full-integration.test.mjs` —— macOS 专属（`skip: process.platform !== 'darwin'`）。**Windows 等价测试是 `setup-full-integration-windows.test.mjs`，在 Windows 上真的运行**（真实证书 + 隔离 home + 沙箱注册表）。
  2. `WPS symlink config is refused and not modified` —— Windows 非管理员建不出文件符号链接（EPERM），未在 Windows 验证。
  3. `WPS replacement retains existing POSIX mode` —— Windows 不保留 POSIX 权限位，未在 Windows 验证。
- `package.json` 有 `"scripts": { "test": "node --test" }`。**在 Windows 的 pwsh 里 `npm` 会解析到 `npm.ps1`，受执行策略限制可能直接被拒**（本机实测报"禁止运行脚本"），所以 CI 里直接 `node --test`。
- CI：`.github/workflows/test.yml`，`windows-latest` + `macos-latest` × Node `20` / `22`，`fail-fast: false`，`timeout-minutes: 20`，零依赖所以没有 `npm ci`。
- **Windows 集成测试会往 runner 的真实证书存储写证书**（`Cert:\CurrentUser\My` + `Cert:\CurrentUser\Root`），收尾按指纹差集删除。GitHub 托管 runner 是一次性的，可以接受；但**不要在有真实用途的机器上随手跑 `node --test`**，它会装一张本地根证书。

## 五、证据等级：哪些验证过、哪些没有

**Windows 真机验证过的**（详见 `docs/windows.md` 第二、三节）：

- 证书：PowerShell 生成根（RSA 3072 / 10 年 / CA:TRUE pathlength=0）+ 叶子（RSA 2048 / 3 年 / SAN localhost / EKU serverAuth），根写进 `CurrentUser\Root` 不需要管理员；PFX 起 HTTPS，`127.0.0.1` 与 `::1` 都完成 TLSv1.3 握手，`/api/health` 200；`close()` 后两个地址都 ECONNREFUSED。
- Office：清单落专属目录 + 注册表指向并回读校验；新旧两条注册并存。
- WPS：`publish.xml` + `authaddin.json` 与 macOS 同构；旧条目逐字保留；第二次运行 `publishChanged=false authChanged=false`（幂等）。
- 旧版完整性：改动前落了 275 个文件的 path/length/sha256 基线，适配后 **273/275 逐字未变、0 个消失**，仅 `authaddin.json` 与 `publish.xml` 两个文件变化（就是本插件必须追加条目的那两个）。
- 剪贴板：3 轮 × 9 用例（多行 / 单行 / 尾部换行 / CRLF / 纯 LF / 纯 CR / 空 / emoji+tab / 20001 字符 / shell 敏感字符）全部 EQUAL，15 轮压力 15/15。
- macOS 代码路径：三个证书函数体与 `v0.2.0-macos` 逐行比对，**还原重命名后逐字一致**；`clipboard.js` 的 `pbpaste`/`pbcopy` 分支逐字保留。

**没有验证的（不要在对外描述里当成已验证）**：

1. **本插件清单在 Office 真正打开加载项后是否进入 `Wef\…\Manifests`** —— 全目录搜 `d3b27f09` 无结果，当时 Office 没运行。已验证的只是清单就位、注册表已写、HTTPS 侧 `/api/health` 与 `/addin/taskpane.html` 都 200。
2. **Office/WPS 加载项本身是否还需要用户在界面手动点一次确认** —— 没验证到。证书信任不再自动替点；Windows 上由 `certutil -user -addstore` 写入当前用户根存储（这条新路径尚未在真实 Windows 上复跑）。
3. **macOS 侧没有在 macOS 真机上跑过回归** —— Windows 侧那台机器没有 macOS，只做了逐行文本比对，**没有执行验证**。合并后请在 macOS 上跑一次 `node --test` 再下结论。
4. **非管理员机器上无法构造文件/目录符号链接**，只验证了 junction。
5. `openssl` 不在 Windows 的 PATH 上，所以 macOS 那套 openssl 证书链路在 Windows 上完全不走；反过来说 Windows 的 PowerShell 证书链路在 macOS 上也不走。

## 六、合并进 main 时请注意

- Windows 适配是**本地合并、未 push** 的状态，合并前请先 `git log --oneline` 确认你看到的就是预期的提交序列。
- 其中有一个提交是 **WIP、真机未复验**：`WIP: 修复 wpp 段落插入把 \r 写成字面量`。它把 `assets/wps-addin/main.js` 里 `wpsConnectorWppInsertTextAtParagraph` 的 `"\\r"` 改成 `"\r"`（原来每次 `wpp.insert_after_paragraph` / `insert_before_paragraph` 会往文档里写字面量 `\r`）。有 VM 回归测试 `test/wpp-paragraph-insert.test.mjs` 覆盖，但**没有在真实 WPS Writer 宿主上复验**。push 到远端或上架前请在 WPS 里实插一段确认。
- `README.md` 里仍有多处只写 macOS 的表述：运行态默认路径写的是 `~/.local/share/…`（Windows 实际在 `%LOCALAPPDATA%\connector-suite-dsh\runtime`），证书信任写的是「登录钥匙串」（Windows 实际是 `Cert:\CurrentUser\Root`），并且「换机器要改什么」和「已知限制」两处还写着「Windows 的证书信任和加载项注册路径不同，`setup.js` 尚未适配」——**这句在本次适配之后已经不成立**。改 README 时请同时给出两个平台的路径，不要只写 macOS 的。
