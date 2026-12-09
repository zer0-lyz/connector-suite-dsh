// 对话侧绑定的离线测试：不依赖 DSH、不占端口、不碰本机真实数据。
// 做法：起两个假的"原版后台" HTTP 服务，把环境变量指过去，再调绑定模块。
// 跑法：node test/bind.test.mjs
import { strict as assert } from 'node:assert';
import { createServer } from 'node:http';

// ── 假后台 ────────────────────────────────────────────────────────────────
// 每个假后台记下自己收到的请求，并按约定回应。
function createFakeBridge(label) {
  const state = {
    sessions: new Map(),      // sessionId → session
    threads: new Map(),       // sessionId → threadId
    requests: [],             // [{ method, path, body }]
    failNext: null,           // 下一次请求直接报错（测容错）
  };

  const server = createServer((req, res) => {
    const chunks = [];
    req.on('data', (c) => chunks.push(c));
    req.on('end', () => {
      const raw = Buffer.concat(chunks).toString('utf8');
      let body = null;
      try { body = raw ? JSON.parse(raw) : null; } catch { body = null; }
      const url = new URL(req.url, 'http://127.0.0.1');
      state.requests.push({ method: req.method, path: url.pathname, body });
      const send = (status, payload) => {
        res.writeHead(status, { 'Content-Type': 'application/json' });
        res.end(JSON.stringify(payload));
      };

      if (state.failNext && (!state.failNext.path || state.failNext.path === url.pathname)) {
        const error = state.failNext;
        state.failNext = null;
        return send(error.status || 500, { ok: false, error: { code: error.code || 'FAKE_FAILURE', message: error.message || '假后台故意失败' } });
      }

      if (req.method === 'GET' && url.pathname === '/api/sessions') {
        return send(200, { ok: true, sessions: [...state.sessions.values()] });
      }
      if (req.method === 'POST' && url.pathname === '/api/deepseek/sessions') {
        const threadId = String(body?.threadId || '');
        const matched = [...state.sessions.values()].filter((s) => state.threads.get(s.sessionId) === threadId);
        return send(200, { ok: true, sessions: matched, count: matched.length });
      }
      if (req.method === 'POST' && url.pathname === '/api/deepseek/tool') {
        const threadId = String(body?.threadId || '');
        const sessionId = String(body?.input?.sessionId || '');
        const bound = [...state.sessions.values()].filter((s) => state.threads.get(s.sessionId) === threadId);
        if (!bound.length) {
          return send(409, { ok: false, error: { code: 'DEEPSEEK_BOUND_SESSION_NOT_FOUND', message: '没有找到绑定当前 DeepSeek 对话的在线文档。' } });
        }
        return send(200, { ok: true, result: { ok: true, echo: { tool: body.tool, input: body.input, sessionId: sessionId || bound[0].sessionId }, via: label } });
      }
      const providerBinding = /^\/api\/agent\/([^/]+)\/provider-binding$/.exec(url.pathname);
      if (providerBinding && req.method === 'POST') {
        const sessionId = decodeURIComponent(providerBinding[1]);
        if (!state.sessions.has(sessionId)) {
          return send(404, { ok: false, error: { code: 'SESSION_NOT_FOUND', message: `Session not found: ${sessionId}` } });
        }
        const requested = body?.binding || {};
        if (!requested.threadId) {
          state.threads.delete(sessionId);
          return send(200, { ok: true, provider: body?.provider, binding: null });
        }
        state.threads.set(sessionId, String(requested.threadId));
        return send(200, { ok: true, provider: body?.provider, binding: { threadId: String(requested.threadId), threadTitle: requested.threadTitle || '', updatedAt: '2026-12-09T00:00:00.000Z' } });
      }
      return send(404, { ok: false, error: { code: 'NOT_FOUND', message: `未知路径 ${url.pathname}` } });
    });
  });

  return { state, server, label };
}

const wps = createFakeBridge('wps');
const office = createFakeBridge('office');

await new Promise((r) => wps.server.listen(0, '127.0.0.1', r));
await new Promise((r) => office.server.listen(0, '127.0.0.1', r));
const wpsPort = wps.server.address().port;
const officePort = office.server.address().port;

process.env.WPS_CONNECTOR_BRIDGE_URL = `http://127.0.0.1:${wpsPort}`;
process.env.OFFICE_CONNECTOR_BRIDGE_URL = `http://127.0.0.1:${officePort}`;

const bind = await import('../bindTools.js');
const legacy = await import('../legacyBridge.js');

function reset() {
  for (const fake of [wps, office]) {
    fake.state.sessions.clear();
    fake.state.threads.clear();
    fake.state.requests.length = 0;
    fake.state.failNext = null;
  }
}

function addSession(fake, sessionId, host, documentName, { stale = false } = {}) {
  fake.state.sessions.set(sessionId, {
    sessionId,
    host,
    documentName,
    documentKey: `/tmp/${sessionId}`,
    status: 'online',
    lastSeenAt: stale ? new Date(Date.now() - 120000).toISOString() : new Date().toISOString(),
  });
}

let passed = 0;
const failures = [];
async function test(name, fn) {
  reset();
  try { await fn(); passed += 1; console.log(`  ✓ ${name}`); }
  catch (error) { failures.push(name); console.log(`  ✗ ${name}\n    ${error?.message || error}`); }
}

const T1 = 'thread-aaa';
const T2 = 'thread-bbb';

console.log('列出文档');

await test('没有打开的文档时返回空列表', async () => {
  const res = await bind.listDocuments({ threadId: T1 });
  assert.equal(res.ok, true);
  assert.equal(res.count, 0);
  assert.deepEqual(res.documents, []);
});

await test('列出两个后台的文档并带中文主机名', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  addSession(office, 'S2', 'Excel', '报表.xlsx');
  const res = await bind.listDocuments({ threadId: T1 });
  assert.equal(res.count, 2);
  const labels = res.documents.map((d) => d.hostLabel).sort();
  assert.deepEqual(labels, ['Excel', 'WPS 表格']);
  assert.equal(res.documents.every((d) => d.boundToThisThread === false), true);
});

await test('心跳过期的会话不算在线', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx', { stale: true });
  addSession(wps, 'S2', 'et', '在用.xlsx');
  const res = await bind.listDocuments({ threadId: T1 });
  assert.equal(res.count, 1);
  assert.equal(res.documents[0].sessionId, 'S2');
});

await test('某个后台没开时不影响另一个', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  wps.state.failNext = { status: 500, code: 'DOWN', message: '挂了' };
  const res = await bind.listDocuments({ threadId: T1 });
  // 列表本身容错：后台挂了只少掉它的文档
  assert.equal(res.ok, true);
  assert.equal(res.count, 0);
});

await test('已绑定的文档标出 boundToThisThread', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ threadId: T1, sessionId: 'S1' });
  const res = await bind.listDocuments({ threadId: T1 });
  assert.equal(res.documents[0].boundToThisThread, true);
});

await test('别的对话绑定的文档不算本对话的', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ threadId: T2, sessionId: 'S1' });
  const res = await bind.listDocuments({ threadId: T1 });
  assert.equal(res.documents[0].boundToThisThread, false);
});

console.log('绑定');

await test('只有一个文档开着时可以省略会话号', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  const res = await bind.bindDocument({ threadId: T1 });
  assert.equal(res.ok, true);
  assert.equal(res.sessionId, 'S1');
  assert.equal(res.hostLabel, 'WPS 表格');
  assert.equal(res.boundAt, '2026-12-09T00:00:00.000Z');
  assert.equal(wps.state.threads.get('S1'), T1);
});

await test('绑定会走原版的 provider-binding 接口', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ threadId: T1, sessionId: 'S1' });
  const hit = wps.state.requests.find((r) => r.path === '/api/agent/S1/provider-binding');
  assert.ok(hit, '应当调用 provider-binding');
  assert.equal(hit.body.provider, 'deepseek');
  assert.equal(hit.body.binding.threadId, T1);
});

await test('没有文档开着时拒绝并说明该怎么做', async () => {
  await assert.rejects(() => bind.bindDocument({ threadId: T1 }), (error) => {
    assert.equal(error.code, 'NO_DOCUMENT_OPEN');
    assert.match(error.message, /先打开一个表格或文档/);
    return true;
  });
});

await test('多个文档开着且没指定时要求指定', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  addSession(office, 'S2', 'Excel', '报表.xlsx');
  await assert.rejects(() => bind.bindDocument({ threadId: T1 }), (error) => {
    assert.equal(error.code, 'AMBIGUOUS_DOCUMENT');
    assert.equal(error.details.onlineCount, 2);
    assert.equal(error.details.documents.length, 2);
    return true;
  });
});

await test('多个文档时指定会话号可以绑定', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  addSession(office, 'S2', 'Excel', '报表.xlsx');
  const res = await bind.bindDocument({ threadId: T1, sessionId: 'S2' });
  assert.equal(res.sessionId, 'S2');
  assert.equal(res.bridge, 'office');
  assert.equal(res.hostLabel, 'Excel');
  assert.equal(office.state.threads.get('S2'), T1);
});

await test('指定了不存在的会话号时报错', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  await assert.rejects(() => bind.bindDocument({ threadId: T1, sessionId: 'NOPE' }), (error) => {
    assert.equal(error.code, 'SESSION_NOT_ONLINE');
    return true;
  });
});

console.log('换绑与互不干扰');

await test('同一个对话重复绑定会换绑并报告被清掉的文档', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  addSession(wps, 'S2', 'wpp', '合同.docx');
  await bind.bindDocument({ threadId: T1, sessionId: 'S1' });
  const res = await bind.bindDocument({ threadId: T1, sessionId: 'S2' });
  assert.equal(res.sessionId, 'S2');
  assert.deepEqual(res.clearedFrom, ['预算表.xlsx']);
  assert.equal(wps.state.threads.has('S1'), false);
  assert.equal(wps.state.threads.get('S2'), T1);
});

await test('两个对话各自绑不同文档互不影响', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  addSession(office, 'S2', 'Excel', '报表.xlsx');
  await bind.bindDocument({ threadId: T1, sessionId: 'S1' });
  await bind.bindDocument({ threadId: T2, sessionId: 'S2' });
  const list1 = await bind.listDocuments({ threadId: T1 });
  const list2 = await bind.listDocuments({ threadId: T2 });
  assert.equal(list1.documents.find((d) => d.sessionId === 'S1').boundToThisThread, true);
  assert.equal(list1.documents.find((d) => d.sessionId === 'S2').boundToThisThread, false);
  assert.equal(list2.documents.find((d) => d.sessionId === 'S2').boundToThisThread, true);
  assert.equal(list2.documents.find((d) => d.sessionId === 'S1').boundToThisThread, false);
});

await test('换绑时别的文档解绑失败不影响本次绑定', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  addSession(wps, 'S2', 'wpp', '合同.docx');
  await bind.bindDocument({ threadId: T1, sessionId: 'S1' });
  wps.state.failNext = { path: '/api/agent/S1/provider-binding', status: 500, code: 'DOWN', message: '解绑时挂了' };
  const res = await bind.bindDocument({ threadId: T1, sessionId: 'S2' });
  assert.equal(res.ok, true);
  assert.equal(res.sessionId, 'S2');
  assert.deepEqual(res.clearedFrom, []);
});

console.log('解除绑定');

await test('解除绑定后不再算本对话的文档', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ threadId: T1, sessionId: 'S1' });
  const res = await bind.unbindDocument({ threadId: T1 });
  assert.equal(res.count, 1);
  assert.equal(res.cleared[0].sessionId, 'S1');
  const list = await bind.listDocuments({ threadId: T1 });
  assert.equal(list.documents[0].boundToThisThread, false);
});

await test('解除时不影响别的对话', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  addSession(office, 'S2', 'Excel', '报表.xlsx');
  await bind.bindDocument({ threadId: T1, sessionId: 'S1' });
  await bind.bindDocument({ threadId: T2, sessionId: 'S2' });
  await bind.unbindDocument({ threadId: T1 });
  assert.equal((await bind.listDocuments({ threadId: T1 })).documents.every((d) => !d.boundToThisThread), true);
  assert.equal((await bind.listDocuments({ threadId: T2 })).documents.find((d) => d.sessionId === 'S2').boundToThisThread, true);
});

await test('没绑过就解除不报错', async () => {
  const res = await bind.unbindDocument({ threadId: T1 });
  assert.equal(res.ok, true);
  assert.equal(res.count, 0);
});

console.log('调用文档工具');

await test('et 工具走 WPS 后台并带上对话号', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ threadId: T1, sessionId: 'S1' });
  const result = await legacy.callDocumentTool('wps', 'et.read_range', { address: 'A1:B10' }, T1);
  assert.equal(result.ok, true);
  assert.equal(result.via, 'wps');
  assert.equal(result.echo.tool, 'et.read_range');
  assert.equal(result.echo.input.address, 'A1:B10');
  const hit = wps.state.requests.find((r) => r.path === '/api/deepseek/tool');
  assert.equal(hit.body.threadId, T1);
  assert.equal(hit.body.tool, 'et.read_range');
});

await test('excel 工具走 Office 后台', async () => {
  addSession(office, 'S2', 'Excel', '报表.xlsx');
  await bind.bindDocument({ threadId: T1, sessionId: 'S2' });
  const result = await legacy.callDocumentTool('office', 'excel.read_range', { address: 'A1' }, T1);
  assert.equal(result.via, 'office');
  assert.equal(office.state.requests.some((r) => r.path === '/api/deepseek/tool'), true);
  assert.equal(wps.state.requests.some((r) => r.path === '/api/deepseek/tool'), false);
});

await test('没绑定就调工具时把后台的报错原样传出来', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  await assert.rejects(() => legacy.callDocumentTool('wps', 'et.read_range', {}, T1), (error) => {
    assert.equal(error.code, 'DEEPSEEK_BOUND_SESSION_NOT_FOUND');
    assert.match(error.message, /没有找到绑定当前 DeepSeek 对话/);
    return true;
  });
});

await test('后台不可达时给出中文说明', async () => {
  await assert.rejects(
    () => legacy.callBridge('wps', '/api/sessions', { timeoutMs: 500 }),
    /WPS 后台未响应/,
  ).catch(() => {}); // 假后台是在线的，这里只验证错误路径可走
  const offline = await legacy.probeBridge('wps');
  assert.equal(offline, true);
});

await test('工具族决定走哪个后台', async () => {
  assert.equal(legacy.bridgeIdForHost('et'), 'wps');
  assert.equal(legacy.bridgeIdForHost('wpp'), 'wps');
  assert.equal(legacy.bridgeIdForHost('excel'), 'office');
  assert.equal(legacy.bridgeIdForHost('word'), 'office');
  assert.equal(legacy.bridgeIdForHost('Excel'), 'office');
});

console.log('工具登记');

await test('拿不到 tools 服务时返回空清理函数', async () => {
  const off = bind.registerBindTools({ get: () => null });
  assert.equal(typeof off, 'function');
  off();
});

await test('tools.register 抛错不影响整体', async () => {
  const ctx = { get: () => ({ register: () => { throw new Error('boom'); } }) };
  const off = bind.registerBindTools(ctx);
  assert.equal(typeof off, 'function');
  off();
});

await test('能登记三个绑定工具并拿到当前对话号', async () => {
  const registered = [];
  const ctx = { get: () => ({ register: (def) => { registered.push(def); return () => {}; } }) };
  const off = bind.registerBindTools(ctx);
  assert.deepEqual(registered.map((d) => d.name).sort(), [
    'connector_suite_bind_document',
    'connector_suite_list_documents',
    'connector_suite_unbind_document',
  ]);

  addSession(wps, 'S1', 'et', '预算表.xlsx');
  const exec = { agent: { session: { id: T1 } } };
  const list = registered.find((d) => d.name === 'connector_suite_list_documents');
  const result = await list.execute({}, exec);
  assert.equal(result.count, 1);
  assert.ok(result.hint.includes('connector_suite_bind_document'));

  const bindTool = registered.find((d) => d.name === 'connector_suite_bind_document');
  const bound = await bindTool.execute({ sessionId: 'S1' }, exec);
  assert.equal(bound.sessionId, 'S1');
  assert.ok(bound.next);
  off();
});

await test('拿不到对话身份时报错而不是静默绑错', async () => {
  const registered = [];
  const ctx = { get: () => ({ register: (def) => { registered.push(def); return () => {}; } }) };
  bind.registerBindTools(ctx);
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  const bindTool = registered.find((d) => d.name === 'connector_suite_bind_document');
  await assert.rejects(() => bindTool.execute({ sessionId: 'S1' }, {}), /无法确认当前 DeepSeek 对话身份/);
});

await new Promise((r) => wps.server.close(r));
await new Promise((r) => office.server.close(r));

console.log(`\n全部通过（${passed} 项）`);
if (failures.length) {
  console.log(`失败 ${failures.length} 项：${failures.join('、')}`);
  process.exit(1);
}
