import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, writeFile, symlink, chmod, lstat, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { inspectSetup, runSetup, installWpsAddin } from '../setup.js';

async function fixture(t) {
  const home = await mkdtemp(join(tmpdir(), 'connector-setup-hardening-'));
  t.after(() => rm(home, { recursive: true, force: true }));
  return home;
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
  const dir = join(home, 'Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons');
  await mkdir(dir, { recursive: true });
  await installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40260' });
  await writeFile(join(dir, 'authaddin.json'), '{broken');
  const status = await inspectSetup({ scope: 'wps', home });
  assert.equal(status.wps.registered, true);
  assert.deepEqual(status.wps.loaded, { wps: false, et: false });
});

test('WPS symlink config is refused and not modified', async (t) => {
  const home = await fixture(t);
  const dir = join(home, 'Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons');
  await mkdir(dir, { recursive: true });
  const outside = join(home, 'outside.xml');
  await writeFile(outside, '<untouched/>');
  await symlink(outside, join(dir, 'publish.xml'));
  await assert.rejects(installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40260' }), /拒绝读取符号链接/);
  assert.equal(await readFile(outside, 'utf8'), '<untouched/>');
  assert.equal((await lstat(join(dir, 'publish.xml'))).isSymbolicLink(), true);
});

test('WPS replacement retains existing POSIX mode', async (t) => {
  const home = await fixture(t);
  const dir = join(home, 'Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons');
  await mkdir(dir, { recursive: true });
  const path = join(dir, 'publish.xml');
  await installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40260' });
  await chmod(path, 0o640);
  await installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40260/' });
  assert.equal((await lstat(path)).mode & 0o777, 0o640);
});
