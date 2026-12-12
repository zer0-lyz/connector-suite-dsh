import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

import { trustedDocumentIdentity, agentStateKey } from '../bindingStore.js';
import { createStore, registerSession } from '../sessionStore.js';

const source = readFileSync(new URL('../assets/office-addin/taskpane.js', import.meta.url), 'utf8');

/**
 * 在沙箱里跑真实的 taskpane.js，只桩掉 Office / Excel / Word / fetch / localStorage。
 * 面板脚本顶层只有取 DOM 节点和绑事件，所以可以整体执行后直接调用内部函数。
 */
function runtime({ host = 'Excel', url = '', name = 'Book1', settings = null, fetchImpl } = {}) {
  const calls = [];
  const stored = new Map();
  const element = () => ({ textContent: '', addEventListener() {} });
  const settingsBag = settings || {
    get(key) { return stored.get(key); },
    set(key, value) { stored.set(key, value); },
    saveAsync(cb) { cb({ status: 'Succeeded' }); },
  };
  const officeContext = {
    document: { url, settings: settingsBag },
    AsyncResultStatus: { Failed: 'Failed' },
  };
  const office = {
    context: officeContext,
    HostType: { Excel: 'Excel', Word: 'Word' },
    StartupBehavior: { load: 'load' },
    addin: { setStartupBehavior: async () => {}, hide: async () => {} },
    onReady() {},
  };
  const excel = {
    run: async (fn) => fn({
      workbook: { name, load() {}, worksheets: { getActiveWorksheet: () => ({}) } },
      sync: async () => {},
    }),
  };
  const word = {
    run: async (fn) => fn({
      document: { properties: { title: name, load() {} }, body: {} },
      sync: async () => {},
    }),
  };
  let uuid = 0;
  const context = vm.createContext({
    location: { origin: 'https://localhost:40261' },
    document: { title: 'Connector Suite DSH', getElementById: () => element() },
    localStorage: {
      getItem: () => null,
      setItem() {},
      removeItem() {},
    },
    crypto: { randomUUID: () => `uuid-${++uuid}` },
    Office: office,
    Excel: excel,
    Word: word,
    setTimeout,
    clearTimeout,
    console: { debug() {}, error() {}, warn() {} },
    fetch: async (url, options = {}) => {
      const body = options.body ? JSON.parse(options.body) : null;
      calls.push({ path: String(url).replace('https://localhost:40261', ''), body });
      if (fetchImpl) return fetchImpl(url, options);
      return {
        ok: true,
        status: 200,
        json: async () => {
          if (String(url).endsWith('/api/handshake')) return { ok: true, token: 'tok' };
          if (String(url).endsWith('/api/sessions/register')) {
            return { ok: true, token: 'tok', session: { sessionId: body.sessionId, operationScope: { mode: 'document' } } };
          }
          return { ok: true, session: {} };
        },
      };
    },
  });
  vm.runInContext(source, context);
  // 源码里的 host 是顶层 let 绑定，不在沙箱对象上，必须在同一个上下文里赋值才生效。
  vm.runInContext(`host = ${JSON.stringify(host)};`, context);
  return { context, calls, exec: (code) => vm.runInContext(code, context), stored };
}

test('未保存的 Excel 文档注册出可验证身份', async () => {
  const r = runtime({ host: 'Excel', url: '', name: '工作簿1' });
  await r.exec('registerSession()');
  const register = r.calls.find((c) => c.path === '/api/sessions/register');
  assert.ok(register, '应该调用注册接口');
  const { body } = register;
  // 服务端 trustedDocumentIdentity 认的 runtime 键格式就是 /^runtime-[A-Za-z0-9-]+$/。
  assert.match(body.documentKey, /^runtime-[A-Za-z0-9-]+$/);
  assert.equal(body.documentIdentity.runtimeKey, body.documentKey);
  assert.equal(body.documentIdentity.url, '');
  // 服务端必须认这个身份，否则面板会标"文档身份无效"。
  const store = createStore();
  const session = registerSession(store, { ...body, host: 'excel' });
  const identity = trustedDocumentIdentity(session);
  assert.equal(identity?.host, 'excel');
  assert.equal(identity?.documentKey, body.documentKey);
  assert.notEqual(agentStateKey(session, 'deepseek'), '');
});

test('未保存的 Word 文档注册出可验证身份', async () => {
  const r = runtime({ host: 'Word', url: '', name: '文档1' });
  await r.exec('registerSession()');
  const { body } = r.calls.find((c) => c.path === '/api/sessions/register');
  assert.match(body.documentKey, /^runtime-/);
  const store = createStore();
  const session = registerSession(store, { ...body, host: 'word' });
  assert.equal(trustedDocumentIdentity(session)?.documentKey, body.documentKey);
});

test('已保存文档用路径当键，不受 runtime 键影响', async () => {
  const r = runtime({ host: 'Excel', url: 'https://x/y.xlsx', name: 'y.xlsx' });
  await r.exec('registerSession()');
  const { body } = r.calls.find((c) => c.path === '/api/sessions/register');
  assert.equal(body.documentKey, 'https://x/y.xlsx');
  const store = createStore();
  const session = registerSession(store, { ...body, host: 'excel' });
  assert.equal(trustedDocumentIdentity(session)?.documentKey, 'https://x/y.xlsx');
});

test('同一个文档重复注册得到同一个会话号', async () => {
  const a = runtime({ host: 'Excel', url: 'https://x/y.xlsx', name: 'y.xlsx' });
  await a.exec('registerSession()');
  const b = runtime({ host: 'Excel', url: 'https://x/y.xlsx', name: 'y.xlsx' });
  await b.exec('registerSession()');
  const idA = a.calls.find((c) => c.path === '/api/sessions/register').body.sessionId;
  const idB = b.calls.find((c) => c.path === '/api/sessions/register').body.sessionId;
  assert.equal(idA, idB);
  assert.match(idA, /^office-excel-[0-9a-z]+$/);
});

test('Excel 与 Word 的同键文档不会撞会话号', async () => {
  const a = runtime({ host: 'Excel', url: 'https://x/y.xlsx', name: 'y.xlsx' });
  await a.exec('registerSession()');
  const b = runtime({ host: 'Word', url: 'https://x/y.xlsx', name: 'y.xlsx' });
  await b.exec('registerSession()');
  const idA = a.calls.find((c) => c.path === '/api/sessions/register').body.sessionId;
  const idB = b.calls.find((c) => c.path === '/api/sessions/register').body.sessionId;
  assert.notEqual(idA, idB);
  assert.match(idB, /^office-word-/);
});

test('文档设置里已有的键被复用，不新生成', async () => {
  const r = runtime({ host: 'Excel', url: '', name: '工作簿1' });
  r.stored.set('connectorSuiteDshRuntimeKey', 'runtime-saved-key');
  await r.exec('registerSession()');
  const { body } = r.calls.find((c) => c.path === '/api/sessions/register');
  assert.equal(body.documentKey, 'runtime-saved-key');
});

test('文档设置不可用时退到内存键，仍然是可验证身份', async () => {
  const r = runtime({
    host: 'Excel',
    url: '',
    name: '工作簿1',
    settings: { get() { throw new Error('unavailable'); }, set() {}, saveAsync(cb) { cb({ status: 'Failed' }); } },
  });
  await r.exec('registerSession()');
  const { body } = r.calls.find((c) => c.path === '/api/sessions/register');
  assert.match(body.documentKey, /^runtime-/);
  const store = createStore();
  assert.ok(trustedDocumentIdentity(registerSession(store, { ...body, host: 'excel' })));
});

test('宿主接口读不出身份就不注册，绝不留下半截身份', async () => {
  const r = runtime({ host: 'Excel', url: '', name: '工作簿1' });
  r.context.Excel.run = async () => { throw new Error('host unavailable'); };
  await assert.rejects(r.exec('registerSession()'));
  assert.equal(r.calls.filter((c) => c.path === '/api/sessions/register').length, 0);
});

test('文档键为空时拒绝注册', async () => {
  const r = runtime({ host: 'Excel', url: '', name: '工作簿1' });
  // officeDocumentKey 是唯一决定键的地方：没有路径、网址、runtime 键就是空串。
  assert.equal(r.exec('officeDocumentKey(null)'), '');
  assert.equal(r.exec('officeDocumentKey({ host: "Excel", name: "x", url: "", fullPath: "", runtimeKey: "" })'), '');
  // 键优先级：路径 > 网址 > runtime 键。
  assert.equal(r.exec('officeDocumentKey({ fullPath: "/a/b.xlsx", url: "https://x/y.xlsx", runtimeKey: "runtime-1" })'), '/a/b.xlsx');
  assert.equal(r.exec('officeDocumentKey({ fullPath: "", url: "https://x/y.xlsx", runtimeKey: "runtime-1" })'), 'https://x/y.xlsx');
  assert.equal(r.exec('officeDocumentKey({ fullPath: "", url: "", runtimeKey: "runtime-1" })'), 'runtime-1');
});

test('文档名不再被任务窗格页面标题污染', async () => {
  const r = runtime({ host: 'Word', url: '', name: '' });
  await r.exec('registerSession()');
  const { body } = r.calls.find((c) => c.path === '/api/sessions/register');
  assert.equal(body.documentIdentity.name, 'Word Document');
  assert.equal(body.documentIdentity.windowTitle, 'Word Document');
});
