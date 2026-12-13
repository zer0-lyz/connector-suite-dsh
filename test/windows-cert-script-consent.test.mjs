// 静态回归测试：不执行 PowerShell，不读取或修改任何系统证书。
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const script = readFileSync(new URL('../scripts/windows/connector-suite-cert.ps1', import.meta.url), 'utf8');

test('根证书信任不自动操作系统确认，并保留手动处理路径', () => {
  assert.doesNotMatch(script, /PostMessageW|SendMessageW|FindYesButton|EnumWindows|SetForegroundWindow|SendKeys/i);
  const add = script.match(/function Add-ToCurrentUserRoot\([^]*?\n\}/)?.[0];
  assert.ok(add, '找不到根信任函数');
  assert.match(add, /throw[^\n]*手动/);
  assert.doesNotMatch(add, /Start-Process|Import-Certificate|\.Add\s*\(|certutil/i);
  assert.match(script, /needsManual\s*=\s*\$true/);
  assert.match(script, /\$trustError\s*=\s*\$_\.Exception\.Message/);
  assert.match(script, /state\s*=\s*\$verified\.state/);
});
