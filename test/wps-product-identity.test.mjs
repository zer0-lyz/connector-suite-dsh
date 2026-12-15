import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';

const root = new URL('../', import.meta.url);
const read = (path) => readFile(new URL(path, root), 'utf8');

test('DSH WPS identity and cache markers are distinct and consistent', async () => {
  const [ribbon, pane, runtime, main] = await Promise.all([
    read('assets/wps-addin/ribbon.xml'), read('assets/wps-addin/pane.html'),
    read('assets/wps-addin/runtime.html'), read('assets/wps-addin/main.js'),
  ]);
  assert.match(ribbon, /<tab id="dshConnectorTab" label="Connector Suite DSH"/);
  assert.match(ribbon, /id="btnShowDshConnectorPane"/);
  assert.doesNotMatch(ribbon, /id="wpsConnectorTab"/);
  assert.match(pane, /<title>Connector Suite DSH<\/title>/);
  assert.match(main, /WPS_CONNECTOR_CLIENT_VERSION = "0\.2\.6"/);
  for (const html of [pane, runtime]) {
    const versions = [...html.matchAll(/<script src="[^"?]+\?v=([^"]+)"/g)].map(m => m[1]);
    assert.ok(versions.length >= 2);
    assert.ok(versions.every(version => version === '20261211-dsh.3'));
  }
});
