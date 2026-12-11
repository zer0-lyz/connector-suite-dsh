import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const pane = readFileSync(new URL('../assets/wps-addin/pane.html', import.meta.url), 'utf8');
const ribbon = readFileSync(new URL('../assets/wps-addin/ribbon.xml', import.meta.url), 'utf8');

test('DSH pane and ribbon expose only connection controls', () => {
  assert.match(ribbon, /btnShowDshConnectorPane/);
  assert.match(ribbon, /dshConnectorTab/);
  assert.match(ribbon, /dshConnectorGroup/);
  assert.doesNotMatch(ribbon, /btnShowAgentChat|btnShowTableSync|btnShowTableFormat/);
  assert.doesNotMatch(pane, /Codex|Agent|localStorage|__wpsConnectorBridgeUrl/);
  assert.match(pane, /resolveWpsConnectorBridgeUrl\(\)/);
  assert.match(pane, /x-connector-token/);
});

test('pane shows session and handles service failure', async () => {
  const elements = Object.fromEntries(['status', 'document', 'session', 'refresh'].map(k => [k, {textContent:'', addEventListener(_name, cb) { this.click = cb; }}]));
  let fail = false;
  const context = { document: {getElementById: id => elements[id]}, window: {addEventListener() {}, wpsConnectorSessionInfo: {}}, location: {search:'?session=abc'}, URLSearchParams, encodeURIComponent,
    resolveWpsConnectorBridgeUrl: () => 'http://localhost:40260', wpsConnectorVerifyBridge: async () => { if (fail) throw Error('offline'); },
    fetch: async url => { if (fail) throw Error('offline'); return {ok:true, json:async () => url.endsWith('/api/handshake') ? {token:'token'} : {ok:true,sessions:[{sessionId:'abc',documentName:'文档'}]}}; }
  };
  vm.createContext(context);
  vm.runInContext(pane.match(/<script>\s*([\s\S]*?)<\/script>/)[1], context);
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(elements.status.textContent, 'DSH 服务已连接');
  assert.equal(elements.document.textContent, '文档');
  fail = true;
  let fetched = false;
  context.fetch = async () => { fetched = true; throw Error('unexpected request'); };
  await elements.refresh.click();
  assert.match(elements.status.textContent, /DSH 服务不可用：offline/);
  assert.equal(fetched, false, 'failed identity check must precede handshake');
});
