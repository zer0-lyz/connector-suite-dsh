// Run on macOS: node --test test/setup-full-integration.test.mjs
// All configuration and the fake security state live in an isolated temporary home.
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, writeFile, chmod, rm, readdir } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, dirname } from 'node:path';
import { execFileSync } from 'node:child_process';
import { runSetup, inspectSetup, resolvePaths, wpsItemKey } from '../setup.js';

test('full setup uses real OpenSSL and isolated simulated keychain, preserves legacy, and is idempotent', { skip: process.platform !== 'darwin' }, async (t) => {
  const root = await mkdtemp(join(tmpdir(), 'connector-full-integration-'));
  t.after(() => rm(root, { recursive: true, force: true }));
  const home = join(root, 'home');
  const bin = join(root, 'bin');
  await mkdir(home, { recursive: true });
  await mkdir(bin);
  const security = join(bin, 'security');
  // Reject every operation and path except the exact temporary-home trust/verify calls.
  await writeFile(security, `#!/bin/sh\nset -eu\nprintf '%s\\n' "$*" >> "$FAKE_SECURITY_LOG"\ncase "$1" in\n  verify-cert) [ "$2" = -c ] && [ "$3" = "$FAKE_CERT_DIR/localhost.pem" ] && [ "$4" = -p ] && [ "$5" = ssl ] && [ "$6" = -s ] && [ "$7" = localhost ] && [ "$#" = 7 ] || exit 91; [ -f "$FAKE_TRUST_STATE" ] ;;\n  add-trusted-cert) [ "$#" = 8 ] && [ "$2" = -d ] && [ "$3" = -r ] && [ "$4" = trustRoot ] && [ "$5" = -k ] && [ "$6" = "$FAKE_HOME/Library/Keychains/login.keychain-db" ] && [ "$7" = "$FAKE_CERT_DIR/office-connector-rootCA.pem" ] && exit 92; exit 93 ;;\n  *) exit 94 ;;\nesac\n`);
  // add-trusted-cert actually has seven arguments; write a separate guarded branch.
  let fake = await readFile(security, 'utf8');
  fake = fake.replace('[ "$#" = 8 ]', '[ "$#" = 7 ]').replace(' && exit 92; exit 93 ;;', ' && { : > "$FAKE_TRUST_STATE"; exit 0; }; exit 93 ;;');
  await writeFile(security, fake); await chmod(security, 0o700);
  const p = resolvePaths(home);
  const oldEnv = { ...process.env };
  Object.assign(process.env, { HOME: home, PATH: `${bin}:/usr/bin:/bin`, FAKE_HOME: home, FAKE_CERT_DIR: p.certDir, FAKE_TRUST_STATE: join(root, 'trusted'), FAKE_SECURITY_LOG: join(root, 'security.log') });
  delete process.env.CONNECTOR_SUITE_DSH_CERT_DIR;
  t.after(() => { for (const key of Object.keys(process.env)) if (!(key in oldEnv)) delete process.env[key]; Object.assign(process.env, oldEnv); });
  const manifestText = await readFile(new URL('../assets/office/manifest.xml', import.meta.url), 'utf8');
  const legacyCert = join(home, '.local/share/office-connector/certs/localhost.pem');
  const legacyKey = join(home, '.local/share/office-connector/certs/localhost-key.pem');
  const legacyOffice = p.officeWef.map((dir) => join(dir, 'office-connector.xml'));
  const legacyBytes = Buffer.from('legacy\x00bytes\xff', 'latin1');
  for (const file of [legacyCert, legacyKey, ...legacyOffice]) { await mkdir(dirname(file), { recursive: true }); await writeFile(file, legacyBytes); }
  await mkdir(p.wpsJsaddons, { recursive: true });
  const publish = '<jsplugins>\n  <jspluginonline name="wps_connector_wps_binding_v7" url="http://127.0.0.1:3891/" enable="enable_dev"/>\n</jsplugins>\n';
  const auth = '{"wps":{"namelist":"legacy","legacy":{"name":"wps_connector_wps_binding_v7","path":"http://127.0.0.1:3891","enable":false}},"et":{"namelist":""}}';
  await writeFile(join(p.wpsJsaddons, 'publish.xml'), publish); await writeFile(join(p.wpsJsaddons, 'authaddin.json'), auth);
  const first = await runSetup({ home, manifestText });
  assert.equal(first.ok, true, JSON.stringify(first));
  assert.deepEqual(first.steps.map((s) => s.step), ['证书', 'Office 加载项', 'WPS 加载项']);
  assert.ok(first.steps.every((s) => s.changed));
  for (const file of [legacyCert, legacyKey, ...legacyOffice]) assert.deepEqual(await readFile(file), legacyBytes);
  const cert = join(p.certDir, 'localhost.pem'); const ca = join(p.certDir, 'office-connector-rootCA.pem');
  assert.match(execFileSync('/usr/bin/openssl', ['verify', '-CAfile', ca, cert], { encoding: 'utf8' }), /: OK/);
  assert.match(execFileSync('/usr/bin/openssl', ['x509', '-in', cert, '-noout', '-text'], { encoding: 'utf8' }), /DNS:localhost/);
  for (const dir of p.officeWef) {
    const xml = await readFile(join(dir, 'connector-suite-dsh.xml'), 'utf8');
    assert.match(xml, /d3b27f09-502e-4677-a0e9-906c2b135de5/i); assert.match(xml, /https:\/\/localhost:40261/);
  }
  const xml = await readFile(join(p.wpsJsaddons, 'publish.xml'), 'utf8'); assert.ok(xml.includes(publish.split('\n')[1]));
  const data = JSON.parse(await readFile(join(p.wpsJsaddons, 'authaddin.json'), 'utf8'));
  assert.deepEqual(data.wps.legacy, JSON.parse(auth).wps.legacy);
  for (const section of ['wps', 'et']) { const name = `connector_suite_dsh_${section}_binding_v1`; const key = wpsItemKey(name, 'http://127.0.0.1:40260'); assert.equal(data[section][key].enable, true); assert.ok(data[section].namelist.split(';').includes(key)); assert.ok(xml.includes(`name="${name}"`)); }
  const backups = await readdir(p.wpsBackupRoot); assert.equal(backups.length, 1);
  assert.equal(await readFile(join(p.wpsBackupRoot, backups[0], 'publish.xml'), 'utf8'), publish);
  assert.equal(await readFile(join(p.wpsBackupRoot, backups[0], 'authaddin.json'), 'utf8'), auth);
  const snapshotPaths = [cert, ca, join(p.certDir, 'localhost-key.pem'), join(p.certDir, 'office-connector-rootCA-key.pem'), ...p.officeWef.map((dir) => join(dir, 'connector-suite-dsh.xml')), join(p.wpsJsaddons, 'publish.xml'), join(p.wpsJsaddons, 'authaddin.json')];
  const snapshots = await Promise.all(snapshotPaths.map((path) => readFile(path)));
  const second = await runSetup({ home, manifestText }); assert.equal(second.ok, true, JSON.stringify(second)); assert.ok(second.steps.every((s) => !s.changed));
  for (let i = 0; i < snapshotPaths.length; i++) assert.deepEqual(await readFile(snapshotPaths[i]), snapshots[i]);
  const status = await inspectSetup({ home, manifestText }); assert.equal(status.certificate.state, 'ready'); assert.ok(status.office.every((x) => x.installed)); assert.equal(status.wps.registered, true);
  const log = await readFile(join(root, 'security.log'), 'utf8'); assert.equal(log.split('\n').filter((x) => x.startsWith('add-trusted-cert ')).length, 1);
});
