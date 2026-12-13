// 静态回归测试：不执行 PowerShell，不读取或修改任何系统证书、ACL 或用户配置。
//
// 背景：证书脚本曾用 Copy-Item / WriteAllBytes 先把 PFX 和含明文 pfxPassphrase 的
// certificate-settings.json 写进继承父目录 ACL 的位置，之后才用 icacls 收紧：
//   1. 存在读取窗口（继承权限里其他本地主体可读）；
//   2. icacls /inheritance:r /grant:r 只移除继承并替换当前用户 ACE，
//      不会清除其它主体已有的显式 ACE，不能保证私密；
//   3. 备份目录里的旧 PFX 与明文设置从未收紧。
// 修复要求：敏感文件必须在创建的同时就带上仅当前用户可访问的 DACL，
// 并且不保留任何既有显式 ACE；导出的 .cer 必须与记录的根指纹一致。
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const script = readFileSync(new URL('../scripts/windows/connector-suite-cert.ps1', import.meta.url), 'utf8');

function functionBody(name) {
  // 函数体里可能有嵌套的 `if (...) { ... }`，所以从声明行读到下一个顶层 `}` 为止。
  // GitHub Actions 的 Windows checkout 会把换行转成 CRLF，这里必须先去掉行尾 \r。
  const lines = script.split('\n').map((line) => line.replace(/\r$/, ''));
  const start = lines.findIndex((line) => new RegExp(`^function ${name}\\b`).test(line));
  assert.ok(start >= 0, `找不到函数 ${name}`);
  const end = lines.findIndex((line, index) => index > start && line === '}');
  assert.ok(end > start, `函数 ${name} 没有闭合`);
  return lines.slice(start, end + 1).join('\n');
}

test('不再使用 icacls 或事后收紧 ACL 的写法', () => {
  assert.doesNotMatch(script, /Invoke-Icacls/);
  assert.doesNotMatch(script, /icacls\.exe/i);
  assert.doesNotMatch(script, /Write-Utf8NoBom/);
  assert.doesNotMatch(script, /\[System\.IO\.File\]::WriteAllBytes/);
  assert.doesNotMatch(script, /\[System\.IO\.File\]::WriteAllText/);
});

test('敏感文件以 CreateNew + 受保护 DACL 原子创建，并校验实际 ACL', () => {
  const body = functionBody('New-PrivateFileStream');
  assert.match(body, /FileMode\]::CreateNew/, '必须 CreateNew，绝不复用既有文件的显式 ACE');
  assert.match(body, /SetAccessRuleProtection\(\$true, \$false\)/, '必须关闭继承并丢弃继承 ACE');
  assert.match(body, /FileSystemAccessRule\(/, '必须只授予当前用户 SID');
  assert.match(body, /\$stream\.GetAccessControl\(\)/, '必须用已打开的句柄回读 ACL，不能另开句柄撞共享冲突');
  assert.doesNotMatch(body, /\[System\.IO\.File\]::GetAccessControl/, '不得另开句柄读取 ACL');
  assert.match(body, /Get-Member -Name GetAccessControl/, '不支持回读时必须显式失败，不能跳过校验');
  assert.match(body, /AreAccessRulesProtected/, '必须校验继承已关闭');
  assert.match(body, /rules\.Count -ne 1/, '必须校验只存在一条 ACE');
  assert.match(body, /Private file ACL verification failed/, '校验失败必须抛错，不能继续写敏感数据');
  assert.match(body, /stream\.Dispose\(\)[\s\S]*throw/, '校验失败必须关闭文件句柄');
  // 句柄必须同时拿到读权限：FileSystemRights::Write 不含 ReadPermissions/READ_CONTROL，
  // 回读 DACL 会抛 UnauthorizedAccessException，整条证书流程失败。
  assert.match(body, /FileSystemRights\]::Modify/, '必须用 Modify 打开句柄，Write 无法回读 ACL');
  assert.doesNotMatch(body, /FileSystemRights\]::Write\s*,/, '不得只用 Write 打开句柄');
});

test('PFX、明文设置与备份都走私密写入路径', () => {
  assert.match(script, /Write-PrivateBytes \$pfxTemp/, 'PFX 必须私密写入');
  assert.match(script, /Write-PrivateBytes \$settingsTemp/, '含明文密码的设置必须私密写入');
  assert.match(script, /Write-PrivateBytes \$cerTemp/, '导出的根证书必须私密写入');
  assert.doesNotMatch(script, /Export-Certificate -Cert \$root -FilePath/, '不得用 Export-Certificate 绕过私密写入');
  assert.match(script, /Copy-PrivateFile \$path \$backupPath/, '备份必须私密写入');
  assert.match(script, /Copy-PrivateFile \$info\.backupPath \$info\.path/, '回滚必须私密写入');
  assert.doesNotMatch(script, /Copy-Item -LiteralPath \$path -Destination \$backupPath/);
});

test('临时文件与目标同目录，保证 Move-Item 不跨卷、不丢失私密 DACL', () => {
  const pfxTemp = script.match(/\$pfxTemp = [^\n]+/)?.[0] ?? '';
  const cerTemp = script.match(/\$cerTemp = [^\n]+/)?.[0] ?? '';
  const settingsTemp = script.match(/\$settingsTemp = [^\n]+/)?.[0] ?? '';
  assert.match(pfxTemp, /Join-Path \$CertDir/);
  assert.match(cerTemp, /Join-Path \$CertDir/);
  assert.match(settingsTemp, /Join-Path \$settingsParent/);
  assert.match(script, /\$settingsParent = Split-Path -Parent \(\[System\.IO\.Path\]::GetFullPath\(\$SettingsPath\)\)/);
});

test('Inspect 校验导出的根证书指纹与记录一致', () => {
  const body = functionBody('Invoke-Inspect');
  assert.match(body, /X509Certificate2\(\$rootCerPath\)/, '必须读取导出的 .cer 本身');
  assert.match(body, /\$exportedRoot\.Thumbprint -ne \$rootThumbprint/, '必须比对指纹');
  assert.match(body, /导出的根证书指纹与 certificate-settings\.json 不一致/);
});
