import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

const source = readFileSync(new URL('../assets/wps-addin/main.js', import.meta.url), 'utf8');
function runtime(host, docs) {
  const calls = [];
  const collection = { get Count() { if (docs.failCount) throw Error('count failed'); return docs.items.length; }, Item(i) { if (docs.failItem === i) throw Error('item failed'); return docs.items[i - 1]; } };
  const app = host === 'et' ? { Workbooks: collection, get ActiveWorkbook() { return docs.items[0] || null; } } : { Documents: collection, get ActiveDocument() { return docs.items[0] || null; } };
  const context = vm.createContext({ location: { origin: 'http://mock' }, console: { error() {} }, setTimeout, clearTimeout, crypto: { randomUUID: (() => { let n = 0; return () => `uuid-${++n}`; })() } });
  vm.runInContext(source, context);
  context.window = {};
  context.Application = app;
  context.mockRequest = async (path, options = {}) => {
    const body = options.body ? JSON.parse(options.body) : null;
    calls.push({ path, body });
    if (path.endsWith('/reconcile')) return { sessions: body.documents.map(d => ({ ...d, host })) };
    if (path.endsWith('/register')) return { session: { ...body } };
    if (path.endsWith('/heartbeat')) return { session: {} };
    return { command: null };
  };
  vm.runInContext('wpsConnectorRequest = mockRequest', context);
  return { context, calls, exec: code => vm.runInContext(code, context) };
}
for (const host of ['et', 'wpp']) {
  test(`${host}: no document does not register a phantom and sends empty reconcile`, async () => {
    const r = runtime(host, { items: [] });
    await r.exec('wpsConnectorRegister({background:true})');
    assert.equal(r.calls.length, 0);
    await r.exec('wpsConnectorReconcile()');
    assert.deepEqual(r.calls.map(c => c.path), ['/api/sessions/reconcile']);
    assert.deepEqual(r.calls[0].body.documents, []);
    await r.exec('wpsConnectorHeartbeat()');
    await r.exec('wpsConnectorPollOnce()');
    assert.equal(r.calls.length, 1);
  });
  test(`${host}: unnamed real object retained and close stops poll and heartbeat`, async () => {
    const docs = { items: [{}] }; const r = runtime(host, docs);
    await r.exec('wpsConnectorRegister({background:true})');
    await r.exec('wpsConnectorReconcile()');
    assert.ok(r.calls[0].body.documentIdentity.runtimeKey);
    assert.equal(r.calls[1].body.documents.length, 1);
    docs.items.length = 0;
    await r.exec('wpsConnectorReconcile()');
    const n = r.calls.length;
    await r.exec('wpsConnectorHeartbeat()'); await r.exec('wpsConnectorPollOnce()');
    assert.equal(r.calls.length, n);
    assert.deepEqual(r.calls.at(-1).body.documents, []);
  });
  test(`${host}: incomplete enumeration never reconciles or keeps stale sessions alive`, async () => {
    const docs = { items: [{ Name: 'one' }, { Name: 'two' }] }; const r = runtime(host, docs);
    await r.exec('wpsConnectorRegister({background:true})'); await r.exec('wpsConnectorReconcile()');
    docs.failItem = 2; const n = r.calls.length;
    await r.exec('wpsConnectorReconcile()'); await r.exec('wpsConnectorHeartbeat()'); await r.exec('wpsConnectorPollOnce()');
    assert.equal(r.calls.length, n);
    docs.failItem = 0; docs.failCount = true;
    await r.exec('wpsConnectorReconcile()'); assert.equal(r.calls.length, n);
  });
}
for (const host of ['et', 'wpp']) {
  test(`${host}: failed document identity reads fail closed`, async () => {
    const broken = { get Name() { throw Error('identity failed'); } };
    const r = runtime(host, { items: [broken] });
    await r.exec('wpsConnectorReconcile()');
    assert.equal(r.calls.length, 0);
  });
  test(`${host}: heartbeat covers all enumerated background documents`, async () => {
    const r = runtime(host, { items: [{ Name: 'one' }, { Name: 'two' }] });
    await r.exec('wpsConnectorRegister({background:true})');
    await r.exec('wpsConnectorReconcile()');
    const expected = r.calls.find(c => c.path.endsWith('/reconcile')).body.documents.map(d => `/api/sessions/${d.sessionId}/heartbeat`).sort();
    r.calls.length = 0;
    await r.exec('wpsConnectorHeartbeat()');
    assert.deepEqual(r.calls.filter(c => c.path.endsWith('/heartbeat')).map(c => c.path).sort(), expected);
  });
}
test('ET polls only documents enumerated by its own runtime', async () => {
  const r = runtime('et', { items: [{ Name: 'one' }, { Name: 'two' }] });
  await r.exec('wpsConnectorRegister({background:true})'); await r.exec('wpsConnectorReconcile()');
  const expected = r.calls.at(-1).body.documents.map(d => `/api/sessions/${d.sessionId}/commands/next`).sort();
  r.calls.length = 0; await r.exec('wpsConnectorPollOnce()');
  assert.deepEqual(r.calls.map(c => c.path).sort(), expected);
});
