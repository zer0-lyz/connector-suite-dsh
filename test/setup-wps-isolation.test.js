import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, writeFile, rm } from 'node:fs/promises';
import { tmpdir, homedir } from 'node:os';
import { join } from 'node:path';
import { installWpsAddin, inspectSetup, runSetup, resolvePaths, wpsItemKey, pruneOfficeRegistrySandbox } from '../setup.js';

const IS_WINDOWS = process.platform === 'win32';
/** 旧版 Office Connector 的证书目录：macOS 在 ~/.local/share 下，Windows 在 %LOCALAPPDATA%\Office Connector 下。 */
const legacyCertDir = () => (IS_WINDOWS
  ? join(process.env.LOCALAPPDATA || join(homedir(), 'AppData', 'Local'), 'Office Connector', 'certs')
  : join(homedir(), '.local/share/office-connector/certs'));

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


test('全量预检发现冲突时不创建证书或写入任何宿主配置', async (t) => {
  const home = await mkdtemp(join(tmpdir(), 'full-setup-preflight-'));
  t.after(() => rm(home, { recursive: true, force: true }));
  t.after(() => pruneOfficeRegistrySandbox(home));
  const p = resolvePaths(home);
  // macOS 有 Excel/Word 两个 wef 目录，Windows 只有一个清单目录；取最后一个，冲突语义相同。
  const dir = p.officeWef[p.officeWef.length - 1];
  await mkdir(dir, { recursive: true });
  const foreign = join(dir, 'connector-suite-dsh.xml');
  await writeFile(foreign, '<OfficeApp><Id>aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa</Id></OfficeApp>');
  const manifestText = '<OfficeApp><Id>4A8F2D9A-1B2D-4BA8-A888-5F6A9638E8C1</Id></OfficeApp>';
  const result = await runSetup({ home, manifestText });
  assert.equal(result.ok, false);
  assert.match(result.steps[0].note, /不属于本插件/);
  assert.equal(await readFile(foreign, 'utf8'), '<OfficeApp><Id>aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa</Id></OfficeApp>');
  await assert.rejects(readFile(join(p.certDir, 'localhost.pem')));
  await assert.rejects(readFile(join(p.wpsJsaddons, 'publish.xml')));
});

test('WPS 状态要求两份配置均完整且启用', async (t) => {
  const home = await mkdtemp(join(tmpdir(), 'wps-status-'));
  t.after(() => rm(home, { recursive: true, force: true }));
  const dir = resolvePaths(home).wpsJsaddons;
  assert.equal((await installWpsAddin({home, wpsAddinUrl:'http://127.0.0.1:40260'})).ok, true);
  await writeFile(join(dir, 'publish.xml'), '<jsplugins></jsplugins>');
  assert.equal((await inspectSetup({home, scope:'wps'})).wps.registered, false);
});


test('Office 目标校验区分启动缺证书与端口异常', async () => {
  const { checkOfficeRegistrationTarget: check } = await import('../setupTool.js');
  assert.equal(check({httpsPort: 40261}, 'https://localhost:40261').ready, true);
  assert.equal(check({httpsPortError: 'ENOENT: no such file'}, undefined).needsRestart, true);
  assert.equal(check({httpsPortError: 'EADDRINUSE'}, undefined).ok, false);
  for (const url of ['https://example.com:40261', 'http://localhost:40261', 'https://localhost:40262', 'https://localhost:40261/evil']) assert.equal(check({httpsPort: 40261}, url).ok, false);
});

test('拒绝旧版证书路径与远程 Office 清单目标', async (t) => {
  const home = await mkdtemp(join(tmpdir(), 'cert-config-'));
  t.after(() => rm(home, { recursive: true, force: true }));
  t.after(() => pruneOfficeRegistrySandbox(home));
  const { installOfficeManifest } = await import('../setup.js');
  const previous = process.env.CONNECTOR_SUITE_DSH_CERT_DIR;
  try {
    process.env.CONNECTOR_SUITE_DSH_CERT_DIR = legacyCertDir();
    assert.throws(() => resolvePaths(), /旧版/);
    process.env.CONNECTOR_SUITE_DSH_CERT_DIR = join(homedir(), '.local/share');
    assert.throws(() => resolvePaths(), /专属/);
    process.env.CONNECTOR_SUITE_DSH_CERT_DIR = join(homedir(), 'Documents');
    assert.throws(() => resolvePaths(), /专属/);
  } finally {
    if (previous === undefined) delete process.env.CONNECTOR_SUITE_DSH_CERT_DIR; else process.env.CONNECTOR_SUITE_DSH_CERT_DIR = previous;
  }
  const result = await installOfficeManifest({home, officeBaseUrl:'https://example.com:40261', manifestText:'<OfficeApp><Id>aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa</Id></OfficeApp>'});
  assert.equal(result.ok, false);
  await assert.rejects(readFile(join(resolvePaths(home).officeWef[0], 'connector-suite-dsh.xml')));
});
