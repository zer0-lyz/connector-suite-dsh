import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import vm from 'node:vm';

const root = new URL('../', import.meta.url);
const read = (path) => readFile(new URL(path, root), 'utf8');

test('WPS product identity, version and cache markers are consistent', async () => {
  const [ribbon, pane, runtime, main, pkg] = await Promise.all([
    read('assets/wps-addin/ribbon.xml'), read('assets/wps-addin/pane.html'),
    read('assets/wps-addin/runtime.html'), read('assets/wps-addin/main.js'), read('package.json'),
  ]);
  assert.match(ribbon, /<tab id="wpsConnectorTab" label="Connector Suite DSH"/);
  assert.match(pane, /<title>Connector Suite DSH<\/title>/);
  assert.match(pane, /id="pageTitle">Connector Suite DSH/);
  assert.equal(pane.match(/const CONNECTOR_SUITE_DSH_VERSION="([^"]+)"/)[1], JSON.parse(pkg).version);
  assert.match(pane, /DSH 插件版本 v0\.1\.0/);
  assert.match(main, /WPS_CONNECTOR_CLIENT_VERSION = "0\.2\.4"/); // legacy component, not product version
  assert.match(main, /WPS_CONNECTOR_CLIENT_BUILD = "2026\.12\.10-dsh\.1"/);
  assert.match(pane, /WPS_CONNECTOR_PANE_BUILD="2026\.12\.10-dsh\.1"/);
  for (const html of [pane, runtime]) {
    const versions = [...html.matchAll(/<script src="[^"?]+\?v=([^"]+)"/g)].map(m => m[1]);
    assert.ok(versions.length >= 2);
    assert.ok(versions.every(version => version === '20261210-dsh.1'));
  }
  assert.match(pane, /id="updateCard" style="display:none"/);
  assert.doesNotMatch(pane, /Promise\.all\(\[loadUpdateStatus\(false\)/);
});

test('connection indicator reflects session endpoint success and failure', async () => {
  const pane = await read('assets/wps-addin/pane.html');
  const source = pane.match(/async function fetchSessions\(\)\{[^\n]+/)[0];
  const indicator = { textContent: '' };
  const context = { URLSearchParams, Date, window: {}, paneSessionId: () => '', paneDocumentKey: () => '',
    PANE_BRIDGE_URL: 'http://localhost', $: () => indicator, state: { sessions: [] },
    activeSession: () => null, selectedAgentProvider: () => 'codex', renderHeader() {}, renderAgent() {}, renderPickers() {},
    paneFetch: async () => ({ json: async () => ({ ok: true, sessions: [] }) }) };
  vm.createContext(context);
  vm.runInContext(source, context);
  await context.fetchSessions();
  assert.equal(indicator.textContent, '连接状态：服务已连接');
  context.paneFetch = async () => { throw new Error('offline'); };
  await assert.rejects(context.fetchSessions(), /offline/);
  assert.equal(indicator.textContent, '连接状态：服务不可用');
});
