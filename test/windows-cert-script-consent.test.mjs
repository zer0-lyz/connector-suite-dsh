// 静态回归测试：不执行 PowerShell，不读取或修改任何系统证书。
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const script = readFileSync(new URL('../scripts/windows/connector-suite-cert.ps1', import.meta.url), 'utf8');

test('根证书信任不自动点击系统确认框，只写当前用户根存储', () => {
  // 不恢复历史上已被删除的“找系统对话框并代点确认”代码。
  assert.doesNotMatch(script, /PostMessageW|SendMessageW|FindYesButton|EnumWindows|SetForegroundWindow|SendKeys/i);
  const add = script.match(/function Add-ToCurrentUserRoot\([^]*?\n\}/)?.[0];
  assert.ok(add, '找不到根信任函数');
  // 写入只走 certutil -user -addstore（当前用户存储，不需要管理员权限，也不自动点击任何系统弹窗）。
  assert.match(add, /certutil\.exe -user -addstore -f Root \$rootCerPath/);
  // 不写机器级存储、不导入系统根、不拼 cmd 命令（只看代码行，不看注释）。
  const addCode = add.split('\n').filter((line) => !/^\s*#/.test(line)).join('\n');
  assert.doesNotMatch(addCode, /certutil\.exe(?! -user -addstore)|Import-Certificate|Start-Process|cmd(?:\.exe)?\s+\/c|Cert:\\LocalMachine/i);
  // 写入前核对导出证书指纹，写入后必须用 .NET 读回根存储确认，不采信退出码。
  assert.match(add, /导出的根证书与要写入的证书指纹不一致/);
  assert.match(add, /Find-InStore "Root" \$Certificate\.Thumbprint/);
  assert.match(add, /退出码/);
});

test('确认信任路径要求指纹与记录一致，并保留失败后的手工指引', () => {
  const confirmed = script.match(/function Invoke-TrustConfirmed\s*\{[^]*?\n\}\n\nfunction /)?.[0];
  assert.ok(confirmed, '找不到 Invoke-TrustConfirmed');
  assert.match(confirmed, /\$ExpectedRootThumbprint/);
  assert.match(confirmed, /确认的指纹与 certificate-settings\.json 记录的根证书指纹不一致/);
  assert.match(confirmed, /未提供用户确认的根证书指纹/);
  assert.match(confirmed, /Add-ToCurrentUserRoot \$root/);
  // 实际写入只保留 Add-ToCurrentUserRoot 一处，避免两条路径行为漂移。
  assert.doesNotMatch(confirmed, /certutil/);
  assert.match(script, /needsManual\s*=\s*\$true/);
  assert.match(script, /\$trustError\s*=\s*\$_\.Exception\.Message/);
  assert.match(script, /state\s*=\s*\$verified\.state/);
});
