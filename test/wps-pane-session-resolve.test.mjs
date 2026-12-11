import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const pane = readFileSync(new URL('../assets/wps-addin/pane.html', import.meta.url), 'utf8');
const script = pane.match(/<script>\s*([\s\S]*?)<\/script>/)[1];

function mount(search, sessions) {
  const elements = Object.fromEntries(['status', 'document', 'session', 'refresh'].map(k => [k, {textContent:'', addEventListener(_name, cb) { this.click = cb; }}]));
  const calls = [];
  const context = { document: {getElementById: id => elements[id]}, window: {addEventListener() {}}, location: {search}, URLSearchParams, encodeURIComponent,
    resolveWpsConnectorBridgeUrl: () => 'http://localhost:40260', wpsConnectorVerifyBridge: async () => {},
    fetch: async url => { calls.push(url); return {ok:true, json:async () => url.endsWith('/api/handshake') ? {token:'token'} : {ok:true,sessions}}; }
  };
  vm.createContext(context);
  vm.runInContext(script, context);
  return { elements, calls };
}
const settle = () => new Promise(resolve => setImmediate(resolve));

test('pane with a session parameter shows exactly that session', async () => {
  const { elements, calls } = mount('?doc=%2Ftmp%2Fa.xlsx&session=wps-et-aaaaa', [{sessionId:'wps-et-aaaaa', documentName:'a.xlsx'}]);
  await settle();
  assert.equal(elements.document.textContent, 'a.xlsx');
  assert.equal(elements.session.textContent, 'wps-et-aaaaa');
  assert.equal(calls.filter(c => c.includes('/api/sessions?')).length, 1);
});

test('pane without a session parameter falls back to the document key', async () => {
  const { elements, calls } = mount('?doc=%2Ftmp%2Fa.xlsx', [{sessionId:'wps-et-aaaaa', documentName:'a.xlsx', documentKey:'/tmp/a.xlsx'}]);
  await settle();
  assert.equal(elements.document.textContent, 'a.xlsx');
  assert.equal(elements.session.textContent, 'wps-et-aaaaa');
  const list = calls.find(c => c.includes('/api/sessions?'));
  assert.ok(list.includes('documentKey='), 'list request is scoped to the document');
  assert.ok(!list.includes('onlyOnline'), 'a saved document may be offline while DSH has it bound');
});

test('pane with neither session nor document reports unregistered', async () => {
  const { elements, calls } = mount('', []);
  await settle();
  assert.equal(elements.document.textContent, '等待文档注册');
  assert.equal(elements.session.textContent, '未注册');
  assert.equal(calls.filter(c => c.includes('/api/sessions?')).length, 1);
});
