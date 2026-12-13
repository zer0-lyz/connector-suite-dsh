// Run on Windows: node --test test/setup-full-integration-windows.test.mjs
// 真实证书流程：PowerShell 在 Cert:\CurrentUser\My 里生成根/叶子证书，并把根写进 Cert:\CurrentUser\Root。
// 文件、注册表全部落在隔离的临时 home 里；证书存储是真实的，所以收尾必须按指纹只删本次新建的那几张。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, writeFile, rm, readdir } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, dirname } from 'node:path';
import { execFileSync } from 'node:child_process';
import { runSetup, inspectSetup, resolvePaths, wpsItemKey, pruneOfficeRegistrySandbox } from '../setup.js';

const IS_WINDOWS = process.platform === 'win32';

function runPowerShell(scriptPath, args = []) {
  return execFileSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', scriptPath, ...args], {
    encoding: 'utf8', windowsHide: true, timeout: 180000, maxBuffer: 8 * 1024 * 1024,
  });
}

/** 列出当前用户证书存储里的全部指纹，用来在收尾时只删本次新建的证书。 */
function listThumbprints(scriptPath) {
  const out = runPowerShell(scriptPath, ['-Mode', 'list']);
  const line = out.trim().split(/\r?\n/).map((s) => s.trim()).filter(Boolean).pop() || '[]';
  return JSON.parse(line);
}

/**
 * 写生成的 .ps1 必须带 UTF-8 BOM。
 * Windows PowerShell 5.1 读无 BOM 文件时按系统 ANSI 代码页（中文机器是 GBK）解码，
 * 中文注释的字节会错位并把紧随其后的换行一起吞掉——注释后面的那行代码被并进注释里，
 * 于是 $trusted 这类变量根本没赋值（实测 rootTrusted 恒为 false，dbgRootTotal=0）。
 */
async function writePs1(path, text) {
  await writeFile(path, `\uFEFF${text}`, 'utf8');
}

test('Windows 全流程：真实证书 + 隔离 home + 沙箱注册表，旧版字节不变且幂等', { skip: !IS_WINDOWS }, async (t) => {
  const root = await mkdtemp(join(tmpdir(), 'connector-suite-dsh-win-full-'));
  const home = join(root, 'home');
  const scripts = join(root, 'scripts');
  await mkdir(home, { recursive: true });
  await mkdir(scripts, { recursive: true });

  const listScript = join(scripts, 'list.ps1');
  // 读证书存储一律走 .NET X509Store，不走 Get-ChildItem Cert:\。
  // 实测：Certificate provider 的 `… | Select-Object -First 1` 早终止管道会假阴性（证书明明在 Root 里，
  // 管道却取到 $null），同一进程里 .NET 读取稳定正确（root=38 my=13 连续多轮一致）。
  // 所以 list/prune 完全不碰 provider；只有 verify 要用 Get-PfxData（PKI 模块），按清单全路径兜底导入。
  const modulePathFix = `# PSModulePath 缺系统模块目录时 PKI 模块不可见，Get-PfxData 会直接找不到命令。
$dirs = @()
if ($env:SystemRoot) { $dirs += (Join-Path $env:SystemRoot 'System32\\WindowsPowerShell\\v1.0\\Modules') }
if ($PSHOME) { $dirs += (Join-Path $PSHOME 'Modules') }
foreach ($d in $dirs) {
  if ((Test-Path -LiteralPath $d) -and (($env:PSModulePath -split ';') -notcontains $d)) { $env:PSModulePath = "$d;$env:PSModulePath" }
}
`;
  // verify.ps1 用到两个模块：PKI（Get-PfxData）与 Microsoft.PowerShell.Security（ConvertTo-SecureString）。
  // CI 的 PSModulePath 不全时，这两个模块都不可见——而且 ConvertTo-SecureString 是"命令能找到、
  // 模块加载不了"（FullyQualifiedErrorId: CouldNotAutoloadMatchingModule），所以不能用 Get-Command 探测，
  // 必须显式 Import-Module 并在失败时抛错。按名导入失败再按 .psd1 全路径导入（与生产脚本同一套自举）。
  const pkiImport = `$moduleNames = @('Microsoft.PowerShell.Security', 'PKI')
foreach ($name in $moduleNames) {
  $loaded = $false
  try { Import-Module -Name $name -ErrorAction Stop; $loaded = $true } catch { }
  if (-not $loaded) {
    foreach ($d in $dirs) {
      $manifest = Join-Path $d "$name\\$name.psd1"
      if (-not (Test-Path -LiteralPath $manifest)) { continue }
      Import-Module -Name $manifest -ErrorAction Stop
      $loaded = $true
      break
    }
  }
  if (-not $loaded) { throw "模块 $name 不可用：PSModulePath=$env:PSModulePath" }
}
`;
  const netStore = `function Get-StoreCertificates([string]$StoreName) {
  $store = New-Object System.Security.Cryptography.X509Certificates.X509Store -ArgumentList @($StoreName, 'CurrentUser')
  $store.Open([System.Security.Cryptography.X509Certificates.OpenFlags]::ReadOnly)
  try { return @($store.Certificates) } finally { $store.Close() }
}
`;
  await writePs1(listScript, `param([string]$Mode = 'list')
$ErrorActionPreference = 'Stop'
${netStore}$all = @()
foreach ($store in @('My','Root')) {
  $all += @(Get-StoreCertificates $store | ForEach-Object { [string]$_.Thumbprint })
}
[Console]::Out.Write(($all | Sort-Object -Unique | ConvertTo-Json -Compress))
`);
  const pruneScript = join(scripts, 'prune.ps1');
  await writePs1(pruneScript, `param([string]$Thumbprints)
$ErrorActionPreference = 'Stop'
foreach ($tp in ($Thumbprints -split ';' | Where-Object { $_ })) {
  $store = New-Object System.Security.Cryptography.X509Certificates.X509Store -ArgumentList @('My', 'CurrentUser')
  $store.Open([System.Security.Cryptography.X509Certificates.OpenFlags]::ReadWrite)
  try {
    foreach ($certificate in @($store.Certificates | Where-Object { $_.Thumbprint -eq $tp })) { $store.Remove($certificate) }
  } finally { $store.Close() }
  # 从 CurrentUser\Root 删证书在无人值守下会弹"安全警告"并报 "UI is not allowed"，直接删注册表键才有效（真机实测）。
  $key = "HKCU:\\Software\\Microsoft\\SystemCertificates\\Root\\Certificates\\$tp"
  if (Test-Path -LiteralPath $key) { Remove-Item -LiteralPath $key -Force -ErrorAction SilentlyContinue }
}
[Console]::Out.Write('done')
`);
  const verifyScript = join(scripts, 'verify.ps1');
  // 参数名必须与 $cfg 区分开：PowerShell 变量不区分大小写，参数叫 $Settings 会被 $settings = … 覆盖成路径字符串。
  await writePs1(verifyScript, `param([string]$PfxPath, [string]$SettingsPath)
$ErrorActionPreference = 'Stop'
${modulePathFix}${pkiImport}${netStore}$cfg = Get-Content -LiteralPath $SettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
$secure = ConvertTo-SecureString -String ([string]$cfg.pfxPassphrase) -AsPlainText -Force
$data = Get-PfxData -FilePath $PfxPath -Password $secure
$leaf = @($data.EndEntityCertificates) | Select-Object -First 1
$rootCert = @($data.OtherCertificates) | Where-Object { $_.Thumbprint -eq [string]$cfg.rootThumbprint } | Select-Object -First 1
# rootTrusted 必须用 .NET X509Store 读：provider 早终止管道会把已信任的根误判成 false。
$trusted = @(Get-StoreCertificates 'Root' | Where-Object { $_.Thumbprint -eq [string]$cfg.rootThumbprint })
$names = @()
if ($leaf.DnsNameList) { $names += @($leaf.DnsNameList | ForEach-Object { if ($_.Unicode) { [string]$_.Unicode } else { [string]$_ } }) }
$result = [ordered]@{
  leafSubject = [string]$leaf.Subject
  leafIssuer = [string]$leaf.Issuer
  leafThumbprint = [string]$leaf.Thumbprint
  leafNotAfter = [string]$leaf.NotAfter
  leafSan = @($names)
  rootSubject = [string]$rootCert.Subject
  rootThumbprint = [string]$rootCert.Thumbprint
  rootTrusted = ($trusted.Count -gt 0)
}
[Console]::Out.Write(($result | ConvertTo-Json -Compress -Depth 6))
`);

  const beforeThumbprints = new Set(listThumbprints(listScript));
  t.after(async () => {
    // 只删本次新建的证书：按指纹差集，绝不按 Subject 删（会误删旧版 Office Connector 的证书）。
    try {
      const created = listThumbprints(listScript).filter((tp) => !beforeThumbprints.has(tp));
      if (created.length) runPowerShell(pruneScript, ['-Thumbprints', created.join(';')]);
    } catch { /* 收尾失败不能盖掉断言失败 */ }
    await pruneOfficeRegistrySandbox(home);
    await rm(root, { recursive: true, force: true });
  });

  const p = resolvePaths(home);
  const manifestText = await readFile(new URL('../assets/office/manifest.xml', import.meta.url), 'utf8');

  // 旧版与第三方文件：必须一个字节都不变。
  const legacyCert = join(home, 'AppData', 'Local', 'Office Connector', 'certs', 'localhost.pem');
  const legacyKey = join(home, 'AppData', 'Local', 'Office Connector', 'certs', 'localhost-key.pem');
  const thirdPartyManifest = join(p.officeWef[0], 'office-connector.xml');
  const legacyBytes = Buffer.from('legacy\x00bytes\xff', 'latin1');
  const thirdPartyText = '<OfficeApp><Id>11111111-2222-3333-4444-555555555555</Id><SourceLocation DefaultValue="https://localhost:40116/addin/taskpane.html" /></OfficeApp>';
  for (const file of [legacyCert, legacyKey]) { await mkdir(dirname(file), { recursive: true }); await writeFile(file, legacyBytes); }
  await mkdir(p.officeWef[0], { recursive: true });
  await writeFile(thirdPartyManifest, thirdPartyText);

  await mkdir(p.wpsJsaddons, { recursive: true });
  const publish = '<jsplugins>\n  <jspluginonline name="wps_connector_wps_binding_v7" url="http://127.0.0.1:3891/" enable="enable_dev"/>\n</jsplugins>\n';
  const auth = '{"wps":{"namelist":"legacy","legacy":{"name":"wps_connector_wps_binding_v7","path":"http://127.0.0.1:3891","enable":false}},"et":{"namelist":""}}';
  await writeFile(join(p.wpsJsaddons, 'publish.xml'), publish);
  await writeFile(join(p.wpsJsaddons, 'authaddin.json'), auth);

  // ── 第一次：从零配置 ──
  // 证书步骤可能复用证书存储里已存在的本插件证书（脚本按 Subject 找根/叶子，这是有意的：
  // settings 丢了也能接回同一张证书），所以它未必报"已改动"；Office 与 WPS 两条必须报"已改动"。
  const first = await runSetup({ home, manifestText });
  assert.equal(first.ok, true, JSON.stringify(first));
  assert.deepEqual(first.steps.map((s) => s.step), ['证书', 'Office 加载项', 'WPS 加载项']);
  assert.ok(first.steps.every((s) => s.ok !== false), JSON.stringify(first.steps));
  assert.equal(first.steps[0].state, 'ready', JSON.stringify(first.steps[0]));
  assert.ok(first.steps.slice(1).every((s) => s.changed), JSON.stringify(first.steps));

  // 旧版证书目录与第三方清单字节不变。
  for (const file of [legacyCert, legacyKey]) assert.deepEqual(await readFile(file), legacyBytes);
  assert.equal(await readFile(thirdPartyManifest, 'utf8'), thirdPartyText);

  // 证书：PFX 链完整、根证书已被 CurrentUser\Root 信任、叶子带 localhost SAN。
  const pfx = join(p.certDir, 'localhost.pfx');
  const rootCer = join(p.certDir, 'connector-suite-dsh-root-ca.cer');
  const settings = JSON.parse(await readFile(p.certSettingsPath, 'utf8'));
  assert.ok(settings.pfxPassphrase && settings.pfxPassphrase.length >= 32, 'PFX 口令应随机且够长');
  const verified = JSON.parse(runPowerShell(verifyScript, ['-PfxPath', pfx, '-SettingsPath', p.certSettingsPath]).trim());
  assert.equal(verified.leafSubject, 'CN=localhost');
  assert.equal(verified.rootSubject, 'CN=Connector Suite DSH Local Root CA');
  assert.equal(verified.leafIssuer, verified.rootSubject, '叶子必须由本插件根证书签发');
  assert.ok(verified.leafSan.includes('localhost'), JSON.stringify(verified.leafSan));
  assert.equal(verified.rootTrusted, true, `根证书必须已写进 Cert:\\CurrentUser\\Root：${JSON.stringify(verified)} / step0=${JSON.stringify(first.steps[0])}`);
  assert.equal(verified.rootThumbprint, settings.rootThumbprint);
  assert.equal(verified.leafThumbprint, settings.leafThumbprint);
  assert.ok(new Date(verified.leafNotAfter).getTime() > Date.now(), '叶子证书不应已过期');
  assert.ok((await readFile(rootCer)).length > 0);

  // Office：清单落盘 + 注册表指向它。
  const manifestPath = join(p.officeWef[0], 'connector-suite-dsh.xml');
  const xml = await readFile(manifestPath, 'utf8');
  assert.match(xml, /d3b27f09-502e-4677-a0e9-906c2b135de5/i);
  assert.match(xml, /https:\/\/localhost:40261/);
  assert.equal(xml.includes('40116'), false);

  // WPS：旧条目保留，新条目写入。
  const publishAfter = await readFile(join(p.wpsJsaddons, 'publish.xml'), 'utf8');
  assert.ok(publishAfter.includes(publish.split('\n')[1]), '旧版 publish.xml 条目必须保留');
  const data = JSON.parse(await readFile(join(p.wpsJsaddons, 'authaddin.json'), 'utf8'));
  assert.deepEqual(data.wps.legacy, JSON.parse(auth).wps.legacy, '旧版认证记录必须保留');
  for (const section of ['wps', 'et']) {
    const name = `connector_suite_dsh_${section}_binding_v1`;
    const key = wpsItemKey(name, 'http://127.0.0.1:40260');
    assert.equal(data[section][key].enable, true);
    assert.ok(data[section].namelist.split(';').includes(key));
    assert.ok(publishAfter.includes(`name="${name}"`));
  }

  // 备份：WPS 两个文件都按读取快照备份。
  const backups = await readdir(p.wpsBackupRoot);
  assert.equal(backups.length, 1);
  assert.equal(await readFile(join(p.wpsBackupRoot, backups[0], 'publish.xml'), 'utf8'), publish);
  assert.equal(await readFile(join(p.wpsBackupRoot, backups[0], 'authaddin.json'), 'utf8'), auth);

  // ── 第二次：幂等，报告"无需改动"且字节不变 ──
  const snapshotPaths = [pfx, rootCer, p.certSettingsPath, manifestPath, thirdPartyManifest, legacyCert, legacyKey,
    join(p.wpsJsaddons, 'publish.xml'), join(p.wpsJsaddons, 'authaddin.json')];
  const snapshots = await Promise.all(snapshotPaths.map((path) => readFile(path)));
  const second = await runSetup({ home, manifestText });
  assert.equal(second.ok, true, JSON.stringify(second));
  assert.ok(second.steps.every((s) => !s.changed), JSON.stringify(second.steps));
  for (let i = 0; i < snapshotPaths.length; i += 1) assert.deepEqual(await readFile(snapshotPaths[i]), snapshots[i], `幂等后 ${snapshotPaths[i]} 不得变化`);

  // 状态检查：证书 ready、Office 已注册（含注册表）、WPS 已注册。
  const status = await inspectSetup({ home, manifestText });
  assert.equal(status.certificate.state, 'ready', JSON.stringify(status.certificate));
  assert.ok(status.office.every((x) => x.installed));
  assert.equal(status.office[0].registered, true, '注册表必须指向本插件清单');
  assert.equal(status.wps.registered, true);
});
