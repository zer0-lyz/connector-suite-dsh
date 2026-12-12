// 一键配置的离线测试。
// 真实写入会改用户的 Office/WPS 配置，所以测试全部在临时主目录里做，不碰真实位置。
// 运行：node test/setup.test.mjs
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, writeFile, rm, readdir, symlink } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, dirname } from 'node:path';
import { rewriteManifestBase, wpsItemKey, installOfficeManifest, installWpsAddin, inspectSetup, resolvePaths, runSetup } from '../setup.js';

let passed = 0;
async function test(name, fn) {
  try { await fn(); passed += 1; console.log(`  通过  ${name}`); }
  catch (error) { console.log(`  失败  ${name}`); console.log(`        ${error.message}`); process.exitCode = 1; }
}

const root = await mkdtemp(join(tmpdir(), 'cs-setup-'));
const home = join(root, 'home');
const p = resolvePaths(home);
console.log(`临时主目录：${home}`);

const ID = '4A8F2D9A-1B2D-4BA8-A888-5F6A9638E8C1';
const manifestText = `<?xml version="1.0"?>
<OfficeApp>
  <Id>${ID}</Id>
  <IconUrl DefaultValue="https://localhost:40116/addin/assets/icon-32.png" />
  <SourceLocation DefaultValue="https://localhost:40116/addin/taskpane.html" />
</OfficeApp>`;

await test('缺少预期清单时不得将缺失文件误报为已安装', async () => {
  const status = await inspectSetup({ home });
  assert.ok(status.office.length > 0);
  assert.ok(status.office.every((entry) => entry.installed === false));
});

console.log('清单地址改写');

await test('地址整体替换，不留旧地址', async () => {
  const out = rewriteManifestBase(manifestText, 'https://localhost:40116', 'https://localhost:40260');
  assert.equal(out.includes('40116'), false);
  assert.equal(out.match(/40260/g).length, 2);
  assert.ok(out.includes(`<Id>${ID}</Id>`));
});

await test('地址相同则原样返回', async () => {
  assert.equal(rewriteManifestBase(manifestText, 'https://localhost:40116', 'https://localhost:40116'), manifestText);
});

await test('地址里的点号不会被当成通配符', async () => {
  const text = 'https://localhostX40116/addin';
  assert.equal(rewriteManifestBase(text, 'https://localhost:40116', 'https://localhost:40260'), text);
});

console.log('Office 清单写入');

await test('首次写入两个目录，内容为改写后的地址', async () => {
  const r = await installOfficeManifest({ manifestText, officeBaseUrl: 'https://localhost:40261', home });
  assert.equal(r.ok, true);
  assert.equal(r.addinId, 'd3b27f09-502e-4677-a0e9-906c2b135de5');
  assert.equal(r.results.length, 2);
  for (const dir of p.officeWef) {
    const text = await readFile(join(dir, 'connector-suite-dsh.xml'), 'utf8');
    assert.ok(text.includes('40261/addin/taskpane.html'));
    assert.equal(text.includes('40116'), false);
  }
});

await test('重复执行不改动（幂等）', async () => {
  const r = await installOfficeManifest({ manifestText, officeBaseUrl: 'https://localhost:40261', home });
  assert.equal(r.ok, true);
  assert.equal(r.results.every((x) => x.changed === false), true);
});

await test('换地址时旧文件被备份', async () => {
  const r = await installOfficeManifest({ manifestText: manifestText.replace('taskpane.html', 'new-taskpane.html'), officeBaseUrl: 'https://localhost:40261', home });
  assert.equal(r.results.every((x) => x.changed === true), true);
  for (const dir of p.officeWef) {
    const text = await readFile(join(dir, 'connector-suite-dsh.xml'), 'utf8');
    assert.ok(text.includes('new-taskpane.html'));
    const backups = await readdir(dir);
    assert.ok(backups.some((name) => name.startsWith('connector-suite-dsh-backup-')), '应当有备份目录');
  }
});

await test('旧版同 Id 清单不被改动', async () => {
  const dir = p.officeWef[0];
  await writeFile(join(dir, 'office-connector.xml'), manifestText);
  await writeFile(join(dir, 'duplicate.xml'), manifestText);
  const r = await installOfficeManifest({ manifestText, officeBaseUrl: 'https://localhost:40261', home });
  assert.equal(r.ok, true);
  assert.equal(await readFile(join(dir, 'office-connector.xml'), 'utf8'), manifestText);
  assert.equal(await readFile(join(dir, 'duplicate.xml'), 'utf8'), manifestText);
});

await test('缺少 Id 的清单被拒绝', async () => {
  const r = await installOfficeManifest({ manifestText: '<OfficeApp></OfficeApp>', officeBaseUrl: 'https://localhost:40261', home });
  assert.equal(r.ok, false);
});

console.log('WPS 加载项注册');

await test('首次注册写入 publish.xml 与 authaddin.json', async () => {
  const r = await installWpsAddin({ wpsAddinUrl: 'http://127.0.0.1:3891', home });
  assert.equal(r.ok, true);
  assert.equal(r.publishChanged, true);
  assert.equal(r.authChanged, true);
  const xml = await readFile(join(p.wpsJsaddons, 'publish.xml'), 'utf8');
  assert.ok(xml.includes('connector_suite_dsh_wps_binding_v1'));
  assert.ok(xml.includes('connector_suite_dsh_et_binding_v1'));
  assert.ok(xml.includes('url="http://127.0.0.1:3891/"'));
  const data = JSON.parse(await readFile(join(p.wpsJsaddons, 'authaddin.json'), 'utf8'));
  assert.equal(typeof data.et, 'object');
  assert.equal(typeof data.wps, 'object');
  const wpsKey = wpsItemKey('connector_suite_dsh_wps_binding_v1', 'http://127.0.0.1:3891');
  assert.equal(data.wps[wpsKey].path, 'http://127.0.0.1:3891');
  assert.equal(data.wps[wpsKey].enable, true);
  assert.ok(data.wps.namelist.split(';').includes(wpsKey));
});

await test('重复注册不改动（幂等）', async () => {
  const r = await installWpsAddin({ wpsAddinUrl: 'http://127.0.0.1:3891', home });
  assert.equal(r.publishChanged, false);
  assert.equal(r.authChanged, false);
});

await test('换地址后旧条目被清掉，只剩新的一条', async () => {
  const r = await installWpsAddin({ wpsAddinUrl: 'http://127.0.0.1:40260', home });
  assert.equal(r.publishChanged, true);
  assert.equal(r.authChanged, true);
  const data = JSON.parse(await readFile(join(p.wpsJsaddons, 'authaddin.json'), 'utf8'));
  const connectorItems = Object.values(data.wps).filter((x) => x && typeof x === 'object' && String(x.name || '').startsWith('connector_suite_dsh_'));
  assert.equal(connectorItems.length, 1, '不应残留旧条目');
  assert.equal(connectorItems[0].path, 'http://127.0.0.1:40260');
  const xml = await readFile(join(p.wpsJsaddons, 'publish.xml'), 'utf8');
  assert.equal(xml.match(/jspluginonline/g).length, 2, 'publish.xml 只应有两个条目');
  assert.equal(xml.includes('3891'), false, '旧地址应被清掉');
});

await test('别的加载项条目被保留', async () => {
  const authPath = join(p.wpsJsaddons, 'authaddin.json');
  const data = JSON.parse(await readFile(authPath, 'utf8'));
  data.wps.foreignkey01 = { enable: true, name: 'someone_else_addin', path: 'http://127.0.0.1:9999' };
  data.wps.namelist = `${data.wps.namelist};foreignkey01`;
  await writeFile(authPath, `${JSON.stringify(data, null, 4)}\n`);
  await installWpsAddin({ wpsAddinUrl: 'http://127.0.0.1:40260', home });
  const after = JSON.parse(await readFile(authPath, 'utf8'));
  assert.equal(after.wps.foreignkey01.name, 'someone_else_addin', '第三方条目应保留');
  assert.ok(after.wps.namelist.split(';').includes('foreignkey01'));
});

await test('原版入口的 enable_dev 和 debug 设置原样保留', async () => {
  const publishPath = join(p.wpsJsaddons, 'publish.xml');
  const old = '    <jspluginonline type="wps" name="wps_connector_wps_binding_v7" enable="enable_dev" debug="code" url="http://127.0.0.1:3891/"/>';
  await writeFile(publishPath, `<?xml version="1.0" encoding="UTF-8"?>\n<jsplugins>\n${old}\n</jsplugins>\n`);
  const r = await installWpsAddin({ wpsAddinUrl: 'http://127.0.0.1:40260', home });
  assert.equal(r.ok, true);
  const xml = await readFile(publishPath, 'utf8');
  assert.ok(xml.includes(old));
  assert.equal(xml.match(/jspluginonline/g).length, 3);
});

await test('旧版认证记录与孤立 namelist 项保留', async () => {
  const authPath = join(p.wpsJsaddons, 'authaddin.json');
  const data = JSON.parse(await readFile(authPath, 'utf8'));
  const legacyName = 'wps_connector_wps_binding_v7';
  const legacyKey = wpsItemKey(legacyName, 'http://127.0.0.1:3891');
  const legacy = { name: legacyName, path: 'http://127.0.0.1:3891', enable: false };
  data.wps[legacyKey] = legacy;
  data.wps.namelist += `;${legacyKey};unresolved`;
  await writeFile(authPath, `${JSON.stringify(data, null, 4)}\n`);
  const r = await installWpsAddin({ wpsAddinUrl: 'http://127.0.0.1:40260', home });
  assert.equal(r.ok, true);
  const after = JSON.parse(await readFile(authPath, 'utf8'));
  assert.deepEqual(after.wps[legacyKey], legacy);
  assert.ok(after.wps.namelist.split(';').includes(legacyKey));
  assert.ok(after.wps.namelist.split(';').includes('unresolved'));
});

await test('authaddin.json 损坏时拒绝修改任一文件', async () => {
  const authPath = join(p.wpsJsaddons, 'authaddin.json');
  const publishPath = join(p.wpsJsaddons, 'publish.xml');
  const previousAuth = await readFile(authPath, 'utf8');
  const previousPublish = await readFile(publishPath, 'utf8');
  await writeFile(authPath, '{ 这不是 JSON');
  const r = await installWpsAddin({ wpsAddinUrl: 'http://127.0.0.1:40260', home });
  assert.equal(r.ok, false);
  assert.equal(await readFile(authPath, 'utf8'), '{ 这不是 JSON');
  assert.equal(await readFile(publishPath, 'utf8'), previousPublish);
  await writeFile(authPath, previousAuth);
});

console.log('状态检查');

await test('inspectSetup 能看出已配置', async () => {
  const s = await inspectSetup({ scope: 'wps', home, wpsAddinUrl: 'http://127.0.0.1:40260' });
  assert.equal(s.scope, 'wps');
  assert.equal('office' in s, false);
  assert.equal(s.wps.registered, true);
  assert.equal(s.wps.publishExists, true);
});

await test('地址不一致时报告未注册', async () => {
  const s = await inspectSetup({ scope: 'wps', home, wpsAddinUrl: 'http://127.0.0.1:39999' });
  assert.equal(s.wps.registered, false);
});

console.log('WPS 键算法');

await test('键由名称和地址共同决定', async () => {
  const a = wpsItemKey('wps_connector_wps_binding_v7', 'http://127.0.0.1:3891');
  const b = wpsItemKey('wps_connector_et_binding_v7', 'http://127.0.0.1:3891');
  const c = wpsItemKey('wps_connector_wps_binding_v7', 'http://127.0.0.1:40260');
  assert.notEqual(a, b);
  assert.notEqual(a, c);
  assert.match(a, /^[0-9a-f]{32}$/);
});

await test('与原安装脚本算法一致', async () => {
  const { createHash } = await import('node:crypto');
  const expected = createHash('sha256').update('wps_connector_wps_binding_v7|http://127.0.0.1:3891').digest('hex').slice(0, 32);
  assert.equal(wpsItemKey('wps_connector_wps_binding_v7', 'http://127.0.0.1:3891'), expected);
});

console.log('安全与原子回滚');

await test('Office 清单第二个目录遇符号链接时拒绝并回滚首个目录', async () => {
  const isoHome = join(root, 'office-rollback-home');
  const isoPaths = resolvePaths(isoHome);
  await mkdir(isoPaths.officeWef[0], { recursive: true });
  await mkdir(isoPaths.officeWef[1], { recursive: true });
  const originalFirst = '<OfficeApp><Id>d3b27f09-502e-4677-a0e9-906c2b135de5</Id><SourceLocation DefaultValue="https://localhost:40116/addin/taskpane.html" /></OfficeApp>';
  await writeFile(join(isoPaths.officeWef[0], 'connector-suite-dsh.xml'), originalFirst);
  const decoy = join(root, 'office-symlink-decoy.xml');
  const decoyBody = '<OfficeApp><Id>d3b27f09-502e-4677-a0e9-906c2b135de5</Id><SourceLocation DefaultValue="https://localhost:40116/addin/taskpane.html" /></OfficeApp>';
  await writeFile(decoy, decoyBody);
  await symlink(decoy, join(isoPaths.officeWef[1], 'connector-suite-dsh.xml'));
  const r = await installOfficeManifest({ manifestText, officeBaseUrl: 'https://localhost:40261', home: isoHome });
  assert.equal(r.ok, false);
  assert.match(r.reason, /符号链接/);
  assert.deepEqual(r.written, []);
  assert.equal(await readFile(join(isoPaths.officeWef[0], 'connector-suite-dsh.xml'), 'utf8'), originalFirst);
  assert.equal(await readFile(decoy, 'utf8'), decoyBody);
});

await test('证书目录为符号链接时拒绝操作', async () => {
  const isoHome = join(root, 'cert-symlink-home');
  const isoPaths = resolvePaths(isoHome);
  const realTarget = join(root, 'cert-symlink-target');
  await mkdir(realTarget, { recursive: true });
  await mkdir(dirname(isoPaths.certDir), { recursive: true });
  await symlink(realTarget, isoPaths.certDir);
  await assert.rejects(
    () => runSetup({ home: isoHome, manifestText, officeBaseUrl: 'https://localhost:40261', wpsAddinUrl: 'http://127.0.0.1:40260' }),
    /证书目录必须为本插件专属 certs 目录/,
  );
});

await test('证书目录内包含符号链接文件时拒绝替换目录', async () => {
  const isoHome = join(root, 'cert-file-symlink-home');
  const isoPaths = resolvePaths(isoHome);
  await mkdir(isoPaths.certDir, { recursive: true });
  const decoy = join(root, 'cert-file-decoy.pem');
  await writeFile(decoy, 'not-a-cert');
  await symlink(decoy, join(isoPaths.certDir, 'localhost.pem'));
  const r = await runSetup({ home: isoHome, manifestText, officeBaseUrl: 'https://localhost:40261', wpsAddinUrl: 'http://127.0.0.1:40260' });
  assert.equal(r.ok, false);
  assert.match(r.steps[0].note, /非本插件文件/);
});

await rm(root, { recursive: true, force: true });
console.log(`\n结果：${passed} 项通过${process.exitCode ? '，有失败项' : ''}`);
