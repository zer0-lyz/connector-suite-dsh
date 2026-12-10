import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, writeFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { installWpsAddin, inspectSetup, runSetup, resolvePaths, wpsItemKey } from '../setup.js';

test('独立注册保留旧入口和其他加载项，重复运行幂等并保留每次备份', async (t) => {
  const home = await mkdtemp(join(tmpdir(), 'wps-setup-isolation-'));
  t.after(() => rm(home, { recursive: true, force: true }));
  const dir = resolvePaths(home).wpsJsaddons;
  await mkdir(dir, { recursive: true });
  const publishPath = join(dir, 'publish.xml');
  const authPath = join(dir, 'authaddin.json');
  const oldEntry = '    <jspluginonline name="wps_connector_wps_binding_v7" url="http://127.0.0.1:3891/" enable="enable_dev" debug="code"/>';
  const other = '    <jspluginonline name="wps_connector_other" url="http://example/" enable="enable_dev" debug="code"/>';
  const publish = `<?xml version="1.0"?>\n<jsplugins>\n${oldEntry}\n${other}\n</jsplugins>\n`;
  const old = { name: 'wps_connector_wps_binding_v7', path: 'http://127.0.0.1:3891', enable: false };
  const auth = JSON.stringify({ wps: { namelist: 'old;orphan', old, orphan: { name: 'unrelated', path: 'other' } }, et: { namelist: 'external', external: { name: 'wps_connector_et_binding_v7', path: 'http://127.0.0.1:3891' } }, extra: { x: 1 } });
  await writeFile(publishPath, publish); await writeFile(authPath, auth);
  const first = await installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40260' });
  assert.equal(first.ok, true);
  const installed = await readFile(publishPath, 'utf8');
  assert.ok(installed.includes(oldEntry)); assert.ok(installed.includes(other));
  const parsed = JSON.parse(await readFile(authPath, 'utf8'));
  assert.deepEqual(parsed.wps.old, old); assert.equal(parsed.et.external.path, 'http://127.0.0.1:3891');
  assert.ok(parsed.wps.namelist.includes('old;orphan'));
  assert.equal(parsed.wps[wpsItemKey('connector_suite_dsh_wps_binding_v1', 'http://127.0.0.1:40260')].path, 'http://127.0.0.1:40260');
  assert.equal(await readFile(join(first.backupDir, 'publish.xml'), 'utf8'), publish);
  assert.equal(await readFile(join(first.backupDir, 'authaddin.json'), 'utf8'), auth);
  const second = await installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40260' });
  assert.equal(second.publishChanged, false); assert.equal(second.authChanged, false);
  const third = await installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40262' });
  assert.equal(third.ok, true); assert.notEqual(third.backupDir, first.backupDir);
  assert.equal(await readFile(join(third.backupDir, 'publish.xml'), 'utf8'), installed);
  const updated = JSON.parse(await readFile(authPath, 'utf8'));
  assert.deepEqual(updated.wps.old, old);
  assert.equal(updated.wps[wpsItemKey('connector_suite_dsh_wps_binding_v1', 'http://127.0.0.1:40262')].path, 'http://127.0.0.1:40262');
});

test('损坏配置拒绝修改任一文件', async (t) => {
  const home = await mkdtemp(join(tmpdir(), 'wps-setup-invalid-'));
  t.after(() => rm(home, { recursive: true, force: true }));
  const dir = resolvePaths(home).wpsJsaddons; await mkdir(dir, { recursive: true });
  const publish = '<jsplugins>\n</jsplugins>\n';
  await writeFile(join(dir, 'publish.xml'), publish);
  await writeFile(join(dir, 'authaddin.json'), '{broken');
  const result = await installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40260' });
  assert.equal(result.ok, false);
  assert.equal(await readFile(join(dir, 'publish.xml'), 'utf8'), publish);
  assert.equal(await readFile(join(dir, 'authaddin.json'), 'utf8'), '{broken');
});

test('wps scope 不读取或写入 Office 与证书，预演不写入', async (t) => {
  const home = await mkdtemp(join(tmpdir(), 'wps-setup-scope-'));
  t.after(() => rm(home, { recursive: true, force: true }));
  const p = resolvePaths(home);
  await mkdir(p.officeWef[0], { recursive: true });
  const original = join(p.officeWef[0], 'office-connector.xml');
  await writeFile(original, 'original-office');
  const dry = await runSetup({ scope: 'wps', home, dryRun: true });
  assert.equal(dry.scope, 'wps'); assert.equal(dry.steps.length, 1);
  assert.equal((await inspectSetup({ scope: 'wps', home })).wps.publishExists, false);
  const result = await runSetup({ scope: 'wps', home });
  assert.equal(result.ok, true); assert.equal(result.steps.length, 1);
  assert.equal(await readFile(original, 'utf8'), 'original-office');
  assert.equal((await inspectSetup({ scope: 'wps', home })).wps.registered, true);
  await assert.rejects(readFile(join(p.certDir, 'localhost.pem')));
});

test('损坏 XML 和 DTD 均 fail closed', async (t) => {
  const home = await mkdtemp(join(tmpdir(), 'wps-setup-bad-xml-'));
  t.after(() => rm(home, { recursive: true, force: true }));
  const dir = resolvePaths(home).wpsJsaddons; await mkdir(dir, { recursive: true });
  for (const xml of ['<jsplugins><broken></jsplugins>', '<!DOCTYPE jsplugins [<!ENTITY x SYSTEM "file:///etc/passwd">]><jsplugins>&x;</jsplugins>']) {
    await writeFile(join(dir, 'publish.xml'), xml);
    const result = await installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40260' });
    assert.equal(result.ok, false);
    assert.equal(await readFile(join(dir, 'publish.xml'), 'utf8'), xml);
    await assert.rejects(readFile(join(dir, 'authaddin.json')));
  }
});

test('写第二文件前发生并发修改时保留外部内容并回滚首文件', async (t) => {
  const home = await mkdtemp(join(tmpdir(), 'wps-setup-race-'));
  t.after(() => rm(home, { recursive: true, force: true }));
  const dir = resolvePaths(home).wpsJsaddons; await mkdir(dir, { recursive: true });
  const xml = '<jsplugins>\n</jsplugins>\n';
  const authPath = join(dir, 'authaddin.json');
  const external = '{"external":true}';
  await writeFile(join(dir, 'publish.xml'), xml);
  await writeFile(authPath, '{}');
  const result = await installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40260', testHooks: { beforeWrite: async (name) => {
    if (name === 'authaddin.json') await writeFile(authPath, external);
  } } });
  assert.equal(result.ok, false); assert.match(result.reason, /已变化/);
  assert.equal(await readFile(authPath, 'utf8'), external);
  assert.equal(await readFile(join(dir, 'publish.xml'), 'utf8'), xml);
});

test('写第二文件失败时回滚首文件', async (t) => {
  const home = await mkdtemp(join(tmpdir(), 'wps-setup-rollback-'));
  t.after(() => rm(home, { recursive: true, force: true }));
  const dir = resolvePaths(home).wpsJsaddons; await mkdir(dir, { recursive: true });
  const xml = '<jsplugins>\n</jsplugins>\n';
  await writeFile(join(dir, 'publish.xml'), xml);
  await writeFile(join(dir, 'authaddin.json'), '{}');
  const result = await installWpsAddin({ home, wpsAddinUrl: 'http://127.0.0.1:40260', testHooks: { beforeWrite: (name) => {
    if (name === 'authaddin.json') throw new Error('simulated failure');
  } } });
  assert.equal(result.ok, false); assert.match(result.reason, /已回滚/);
  assert.equal(await readFile(join(dir, 'publish.xml'), 'utf8'), xml);
  assert.equal(await readFile(join(dir, 'authaddin.json'), 'utf8'), '{}');
});
