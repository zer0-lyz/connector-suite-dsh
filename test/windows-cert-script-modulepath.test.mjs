// 回归：PSModulePath 缺 $PSHOME\Modules 时 Cert: 驱动器不注册。
//
// 背景：Cert: 驱动器由 Microsoft.PowerShell.Security 模块的 Certificate provider 提供。
// 当 PSModulePath 只剩 pwsh 7 的目录（GitHub Actions runner 上常见）时，
// New-SelfSignedCertificate / Get-PfxData / Export-Certificate 这些 cmdlet 都还在，
// 但 provider 没注册，于是证书流程报
//   "Cannot find drive. A drive with the name 'Cert' does not exist."
// 很容易误判成证书功能缺失。脚本必须在开头自举恢复 provider，而不是要求调用方传对环境。
// 只导入 PKI 无效（实测），必须导入 Microsoft.PowerShell.Security。
//
// 用 -Action Probe：它真的走一遍 Cert:\CurrentUser\My，不创建也不删除任何证书。
// 注意不能拿 -Action Inspect 来测——证书目录为空时它会提前 return，根本碰不到 provider，
// 去掉自举也照样通过（实测），钉不住这个 bug。
import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

const IS_WINDOWS = process.platform === 'win32';
const SCRIPT = fileURLToPath(new URL('../scripts/windows/connector-suite-cert.ps1', import.meta.url));

/** 一个肯定不含 Windows PowerShell 系统模块的 PSModulePath。 */
const BROKEN_PSMODULEPATH = join(tmpdir(), 'connector-suite-dsh-no-such-modules');

function runProbe(env) {
  const out = execFileSync('powershell.exe', [
    '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
    '-File', SCRIPT, '-Action', 'Probe',
    '-CertDir', join(tmpdir(), 'connector-suite-dsh-probe-unused', 'certs'),
    '-SettingsPath', join(tmpdir(), 'connector-suite-dsh-probe-unused', 'config', 'certificate-settings.json'),
  ], { encoding: 'utf8', windowsHide: true, timeout: 120000, maxBuffer: 4 * 1024 * 1024, env });
  assert.notEqual(out.trim(), '', '证书脚本必须输出 base64(JSON)');
  try {
    return JSON.parse(Buffer.from(out.trim(), 'base64').toString('utf8'));
  } catch {
    assert.fail(`证书脚本输出不是 base64(JSON)：${out.trim()}`);
    return null;
  }
}

test('PSModulePath 不含系统模块目录时，证书脚本仍能拿到 Cert: 驱动器', { skip: !IS_WINDOWS }, () => {
  const parsed = runProbe({ ...process.env, PSModulePath: BROKEN_PSMODULEPATH });
  assert.equal(parsed.ok, true, `自举失败：${JSON.stringify(parsed)}`);
  assert.equal(parsed.certDrive, true);
  assert.ok(Number.isInteger(parsed.myCount) && parsed.myCount >= 0,
    `Cert:\\CurrentUser\\My 应可枚举，实际 myCount=${parsed.myCount}`);
});

test('PSModulePath 正常时，自举不改变任何行为', { skip: !IS_WINDOWS }, () => {
  const parsed = runProbe(process.env);
  assert.equal(parsed.ok, true, JSON.stringify(parsed));
  assert.ok(Number.isInteger(parsed.myCount) && parsed.myCount >= 0);
});
