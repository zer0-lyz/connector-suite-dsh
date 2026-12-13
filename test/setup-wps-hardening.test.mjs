import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, writeFile, symlink, chmod, lstat, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { inspectSetup, runSetup, installWpsAddin, resolveWpsPaths } from '../setup.js';

const IS_WINDOWS = process.platform === 'win32';

async function fixture(t) {
  const home = await mkdtemp(join(tmpdir(), 'connector-setup-hardening-'));
  t.after(() => rm(home, { recursive: true, force: true }));
  return home;
}

// WPS 注册目录按平台取：macOS 在容器内 jsaddons，Windows 在 %APPDATA%\kingsoft\wps\jsaddons。
// 写死任一侧都会让夹具建在错误的位置，断言全部落空。
function wpsDir(home) {
  return resolveWpsPaths(home).wpsJsaddons;
}

test('WPS-only setup ignores invalid certificate override', async (t) => {
  const home = await fixture(t);
  const old = process.env.CONNECTOR_SUITE_DSH_CERT_DIR;
  process.env.CONNECTOR_SUITE_DSH_CERT_DIR = 'relative-certificate-path';
  t.after(() => old === undefined ? delete process.env.CONNECTOR_SUITE_DSH_CERT_DIR : process.env.CONNECTOR_SUITE_DSH_CERT_DIR = old);
  const result = await runSetup({ scope: 'wps', home, dryRun: true });
  assert.equal(result.scope, 'wps');
  assert.equal(result.ok, true);
  assert.equal((await inspectSetup({ scope: 'wps', home })).scope, 'wps');
});

test('WPS status trusts valid publish XML despite malformed auth cache', async (t) => {
  const home = await fixture(t);
  const dir = wpsDir(home);
  await mkdir(dir, { recursive: true });
  await installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40260' });
  await writeFile(join(dir, 'authaddin.json'), '{broken');
  const status = await inspectSetup({ scope: 'wps', home });
  assert.equal(status.wps.registered, true);
  assert.deepEqual(status.wps.loaded, { wps: false, et: false });
});

test('WPS symlink config is refused and not modified', async (t) => {
  const home = await fixture(t);
  const dir = wpsDir(home);
  await mkdir(dir, { recursive: true });
  const outside = join(home, 'outside.xml');
  await writeFile(outside, '<untouched/>');
  try {
    await symlink(outside, join(dir, 'publish.xml'));
  } catch (error) {
    // 非管理员的 Windows 建不了文件符号链接（EPERM），这条在这里无法构造。
    // 不算验证通过：符号链接拒绝在 Windows 上仍属未实测。
    if (IS_WINDOWS && error.code === 'EPERM') return t.skip('Windows 非管理员无法创建文件符号链接（EPERM），本条未在 Windows 验证');
    throw error;
  }
  await assert.rejects(installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40260' }), /拒绝读取符号链接/);
  assert.equal(await readFile(outside, 'utf8'), '<untouched/>');
  assert.equal((await lstat(join(dir, 'publish.xml'))).isSymbolicLink(), true);
});

test('WPS replacement retains existing POSIX mode', { skip: IS_WINDOWS ? 'Windows 不保留 POSIX 权限位，原权限保持断言无法在 Windows 验证' : false }, async (t) => {
  const home = await fixture(t);
  const dir = wpsDir(home);
  await mkdir(dir, { recursive: true });
  const path = join(dir, 'publish.xml');
  await installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40260' });
  await chmod(path, 0o640);
  await installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40260/' });
  assert.equal((await lstat(path)).mode & 0o777, 0o640);
});
