// Run on Windows: node --test test/setup-office-registry-windows.test.mjs
// 只覆盖 Windows 独有的注册表那一层：沙箱键按 home 派生，全部落在
// HKCU\SOFTWARE\ConnectorSuiteDSH\Sandbox 下，绝不碰真实的 Wef\Developer。
//
// 回归重点（真机踩过的坑）：
//   PowerShell 不认反斜杠转义，脚本里写 "{\"ok\":true}" 会解析失败，
//   于是回滚和收尾清理都"发了命令但什么都没做"，而且没人发现。
//   所以这里每一条都用独立的 PowerShell 进程回读注册表来断言，不信返回值。
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, writeFile, rm } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
import { installOfficeManifest, resolvePaths, pruneOfficeRegistrySandbox } from '../setup.js';

const IS_WINDOWS = process.platform === 'win32';

const ID = 'd3b27f09-502e-4677-a0e9-906c2b135de5';
const manifestText = `<?xml version="1.0"?>
<OfficeApp>
  <Id>4A8F2D9A-1B2D-4BA8-A888-5F6A9638E8C1</Id>
  <SourceLocation DefaultValue="https://localhost:40116/addin/taskpane.html" />
</OfficeApp>`;

/** 独立进程读注册表：键不存在返回 null，否则返回字符串值。 */
function readRegistry(key, name) {
  const script = `$ErrorActionPreference='Stop'
$path='${key.replace(/'/g, "''")}'
$name='${name.replace(/'/g, "''")}'
if (-not (Test-Path -LiteralPath $path)) { [Console]::Out.Write('<ABSENT>'); exit 0 }
try { $v = (Get-ItemProperty -Path $path -Name $name -ErrorAction Stop).$name; [Console]::Out.Write([string]$v) }
catch { [Console]::Out.Write('<NOVALUE>') }`;
  return execFileSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-EncodedCommand',
    Buffer.from(script, 'utf16le').toString('base64')], { encoding: 'utf8', windowsHide: true, timeout: 60000 }).trim();
}

function writeRegistry(key, name, value) {
  const script = `$ErrorActionPreference='Stop'
$path='${key.replace(/'/g, "''")}'
$name='${name.replace(/'/g, "''")}'
$value='${value.replace(/'/g, "''")}'
if (-not (Test-Path -LiteralPath $path)) { New-Item -Path $path -Force | Out-Null }
New-ItemProperty -Path $path -Name $name -Value $value -PropertyType String -Force | Out-Null`;
  execFileSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-EncodedCommand',
    Buffer.from(script, 'utf16le').toString('base64')], { encoding: 'utf8', windowsHide: true, timeout: 60000 });
}

async function freshHome(t, prefix) {
  const home = await mkdtemp(join(tmpdir(), prefix));
  t.after(() => rm(home, { recursive: true, force: true }));
  t.after(() => pruneOfficeRegistrySandbox(home));
  const p = resolvePaths(home);
  await mkdir(p.officeWef[0], { recursive: true });
  return { home, p, manifestPath: join(p.officeWef[0], 'connector-suite-dsh.xml') };
}

/** 键不存在、键在但没有本插件的值，两种都算"注册表里没有本插件条目"。 */
function assertNoRegistryValue(key, name, label) {
  const got = readRegistry(key, name);
  assert.ok(got === '<ABSENT>' || got === '<NOVALUE>', `${label}：注册表里不应有本插件条目，实际读到 ${got}`);
}

test('正常写入：清单落盘 + 注册表指向它 + 回读一致', { skip: !IS_WINDOWS }, async (t) => {
  const { p, manifestPath } = await freshHome(t, 'cs-reg-ok-');
  const r = await installOfficeManifest({ manifestText, officeBaseUrl: 'https://localhost:40261', home: p.home });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.registryChanged, true);
  assert.equal(readRegistry(p.officeRegistryKey, ID), manifestPath);
  assert.match(await readFile(manifestPath, 'utf8'), /https:\/\/localhost:40261/);
});

test('重复执行不改注册表（幂等）', { skip: !IS_WINDOWS }, async (t) => {
  const { p, manifestPath } = await freshHome(t, 'cs-reg-idem-');
  assert.equal((await installOfficeManifest({ manifestText, home: p.home })).ok, true);
  const second = await installOfficeManifest({ manifestText, home: p.home });
  assert.equal(second.ok, true);
  assert.equal(second.registryChanged, false, '第二次不得再写注册表');
  assert.equal(readRegistry(p.officeRegistryKey, ID), manifestPath);
});

test('注册表写失败：清单回滚、注册表不留半成品', { skip: !IS_WINDOWS }, async (t) => {
  const { p, manifestPath } = await freshHome(t, 'cs-reg-writefail-');
  const r = await installOfficeManifest({
    manifestText, home: p.home,
    testHooks: { writeRegistry: async () => ({ ok: false, reason: '模拟写入失败' }) },
  });
  assert.equal(r.ok, false);
  assert.match(r.reason, /注册表写入失败/);
  assert.equal(r.registryRestored, true, `注册表必须还原：${r.reason}`);
  assert.equal(existsSync(manifestPath), false, '清单必须回滚删除，不能留下"清单在、注册没有"的半成品');
  assertNoRegistryValue(p.officeRegistryKey, ID, '注册表写失败后');
});

test('注册表回读不一致：清单回滚且旧值还原', { skip: !IS_WINDOWS }, async (t) => {
  const { p, manifestPath } = await freshHome(t, 'cs-reg-readback-');
  // 先放一条指向已不存在路径的旧值：允许接管（残留注册），回滚时必须原样还原。
  const stale = join(p.officeWef[0], 'gone-away', 'connector-suite-dsh.xml');
  writeRegistry(p.officeRegistryKey, ID, stale);
  const r = await installOfficeManifest({
    manifestText, home: p.home,
    testHooks: { readRegistry: async () => ({ exists: true, value: 'C:\\somewhere\\else.xml' }) },
  });
  assert.equal(r.ok, false);
  assert.match(r.reason, /注册表回读校验失败/);
  assert.equal(r.registryRestored, true, `注册表必须还原：${r.reason}`);
  assert.equal(existsSync(manifestPath), false, '清单必须回滚');
  assert.equal(readRegistry(p.officeRegistryKey, ID), stale, '旧注册值必须原样还在');
});

test('同 Id 已指向第三方清单时拒绝覆盖，且不改动任何东西', { skip: !IS_WINDOWS }, async (t) => {
  const { p, manifestPath } = await freshHome(t, 'cs-reg-foreign-');
  const foreignDir = join(p.officeWef[0], 'third-party');
  await mkdir(foreignDir, { recursive: true });
  const foreignManifest = join(foreignDir, 'someone-else.xml');
  const foreignText = '<OfficeApp><Id>aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa</Id></OfficeApp>';
  await writeFile(foreignManifest, foreignText);
  writeRegistry(p.officeRegistryKey, ID, foreignManifest);

  const r = await installOfficeManifest({ manifestText, home: p.home });
  assert.equal(r.ok, false);
  assert.match(r.reason, /已指向其他清单/);
  assert.equal(readRegistry(p.officeRegistryKey, ID), foreignManifest, '第三方注册不得被覆盖');
  assert.equal(await readFile(foreignManifest, 'utf8'), foreignText);
  assert.equal(existsSync(manifestPath), false, '冲突时不得落下本插件清单');
});

test('同 Id 已指向本插件清单时允许接管（目录搬家场景）', { skip: !IS_WINDOWS }, async (t) => {
  const { p, manifestPath } = await freshHome(t, 'cs-reg-takeover-');
  const oldDir = join(p.officeWef[0], 'old-location');
  await mkdir(oldDir, { recursive: true });
  const oldManifest = join(oldDir, 'connector-suite-dsh.xml');
  await writeFile(oldManifest, '<OfficeApp><Id>d3b27f09-502e-4677-a0e9-906c2b135de5</Id></OfficeApp>');
  writeRegistry(p.officeRegistryKey, ID, oldManifest);

  const r = await installOfficeManifest({ manifestText, home: p.home });
  assert.equal(r.ok, true, JSON.stringify(r));
  assert.equal(r.registryChanged, true);
  assert.equal(readRegistry(p.officeRegistryKey, ID), manifestPath);
  assert.equal(await readFile(oldManifest, 'utf8'), '<OfficeApp><Id>d3b27f09-502e-4677-a0e9-906c2b135de5</Id></OfficeApp>', '旧清单不得被改写');
});

test('注册表里的相对路径一律拒绝', { skip: !IS_WINDOWS }, async (t) => {
  const { p, manifestPath } = await freshHome(t, 'cs-reg-relative-');
  writeRegistry(p.officeRegistryKey, ID, 'relative\\connector-suite-dsh.xml');
  const r = await installOfficeManifest({ manifestText, home: p.home });
  assert.equal(r.ok, false);
  assert.match(r.reason, /不是绝对路径/);
  assert.equal(readRegistry(p.officeRegistryKey, ID), 'relative\\connector-suite-dsh.xml');
  assert.equal(existsSync(manifestPath), false);
});

test('pruneOfficeRegistrySandbox 真的删掉了键（回归：脚本解析失败会静默失效）', { skip: !IS_WINDOWS }, async (t) => {
  const { p } = await freshHome(t, 'cs-reg-prune-');
  assert.equal((await installOfficeManifest({ manifestText, home: p.home })).ok, true);
  assert.equal(readRegistry(p.officeRegistryKey, ID) !== '<ABSENT>', true, '前置条件：键已存在');
  assert.equal(await pruneOfficeRegistrySandbox(p.home), true);
  assert.equal(readRegistry(p.officeRegistryKey, ID), '<ABSENT>', '键必须真的没了');
  // 再调一次也应是幂等成功（键已不存在）。
  assert.equal(await pruneOfficeRegistrySandbox(p.home), true);
});

test('pruneOfficeRegistrySandbox 不碰真实的 Wef\\Developer', { skip: !IS_WINDOWS }, async (t) => {
  const real = 'HKCU:\\SOFTWARE\\Microsoft\\Office\\16.0\\Wef\\Developer';
  const before = readRegistry(real, ID);
  const home = await mkdtemp(join(tmpdir(), 'cs-reg-prune-real-'));
  t.after(() => rm(home, { recursive: true, force: true }));
  await pruneOfficeRegistrySandbox(home);
  assert.equal(readRegistry(real, ID), before, '真实开发者键必须原样不动');
});
