// 面板接口的离线测试。
//
// 面板接口和 DSH 同源，不需要加载项那套握手标识，所以这里直接调 handlePaneFetch，
// 用假后台顶替两个真实 bridge（沿用 bind.test.mjs 的做法）。
import assert from 'node:assert/strict';
import { createServer } from 'node:http';

function createFakeBridge(label) {
  const state = { sessions: new Map(), threads: new Map(), requests: [], failNext: null };
  const server = createServer(async (req, res) => {
    const chunks = [];
    for await (const chunk of req) chunks.push(chunk);
    const raw = Buffer.concat(chunks).toString('utf8');
    const body = raw ? JSON.parse(raw) : {};
    const path = (req.url || '/').split('?')[0];
    state.requests.push({ method: req.method, path, body });

    const send = (status, payload) => {
      res.writeHead(status, { 'content-type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify(payload));
    };
    if (state.failNext && state.failNext.path === path) {
      const fail = state.failNext;
      state.failNext = null;
      return send(fail.status || 500, { ok: false, error: { code: fail.code, message: fail.message } });
    }

    if (path === '/api/health') return send(200, { ok: true, label });
    if (path === '/api/sessions') {
      return send(200, { ok: true, sessions: [...state.sessions.values()], count: state.sessions.size });
    }
    if (path === '/api/deepseek/sessions') {
      const bound = [...state.threads.get(body.threadId) || []];
      return send(200, { ok: true, sessions: bound.map((id) => state.sessions.get(id)).filter(Boolean) });
    }
    const bindMatch = /^\/api\/agent\/([^/]+)\/provider-binding$/.exec(path);
    if (bindMatch) {
      const sessionId = decodeURIComponent(bindMatch[1]);
      const binding = body.binding || {};
      // 先把这个会话从所有对话上摘掉
      for (const [tid, ids] of state.threads) {
        state.threads.set(tid, ids.filter((id) => id !== sessionId));
      }
      if (binding.threadId) {
        const ids = state.threads.get(binding.threadId) || [];
        ids.push(sessionId);
        state.threads.set(binding.threadId, ids);
      }
      return send(200, { ok: true, binding: { threadId: binding.threadId || null, updatedAt: new Date().toISOString() } });
    }
    return send(404, { ok: false, error: { code: 'NOT_FOUND', message: path } });
  });
  return { state, server, label };
}

const wps = createFakeBridge('wps');
const office = createFakeBridge('office');
await new Promise((r) => wps.server.listen(0, '127.0.0.1', r));
await new Promise((r) => office.server.listen(0, '127.0.0.1', r));
process.env.WPS_CONNECTOR_BRIDGE_URL = `http://127.0.0.1:${wps.server.address().port}`;
process.env.OFFICE_CONNECTOR_BRIDGE_URL = `http://127.0.0.1:${office.server.address().port}`;

const { handlePaneFetch, PANE_ROUTES } = await import('../paneRoutes.js');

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

const call = (path, { method = 'POST', body = {}, admit } = {}) => handlePaneFetch(
  new Request(`http://127.0.0.1${path}`, {
    method,
    headers: { 'content-type': 'application/json' },
    body: method === 'GET' ? undefined : JSON.stringify(body),
  }),
  { admit, state: { startedAt: '2026-01-01T00:00:00.000Z', fixedPort: 40260, documentToolCount: 27 } },
);

console.log('路由清单');

await test('面板接口清单固定为六条', () => {
  assert.deepEqual(PANE_ROUTES, [
    ['pane/status', ['GET']],
    ['pane/documents', ['POST']],
    ['pane/bind', ['POST']],
    ['pane/unbind', ['POST']],
    ['pane/setup/check', ['GET']],
    ['pane/setup/run', ['POST']],
  ]);
});

console.log('状态');

await test('状态接口返回两个后台的连通情况', async () => {
  const res = await call('/api/connector/pane/status', { method: 'GET' });
  assert.equal(res.status, 200);
  const body = await res.json();
  assert.equal(body.ok, true);
  assert.equal(body.plugin, 'connector-suite-dsh');
  assert.equal(body.fixedPort, 40260);
  assert.equal(body.documentToolCount, 27);
  assert.equal(body.bridges.length, 2);
  assert.equal(body.bridges[0].reachable, true);
});

await test('后台没开时状态接口仍返回，reachable 为 false', async () => {
  // 不能真的关端口：BRIDGES 在模块载入时就把地址定下来了，重开端口也指向旧地址。
  // 让它对 /api/sessions 返回错误即可。
  wps.state.failNext = { path: '/api/sessions', status: 500, code: 'DOWN', message: '后台不可用' };
  const res = await call('/api/connector/pane/status', { method: 'GET' });
  const body = await res.json();
  assert.equal(body.ok, true);
  assert.equal(body.bridges.find((b) => b.id === 'wps').reachable, false);
  assert.equal(body.bridges.find((b) => b.id === 'office').reachable, true);
});

console.log('文档列表');

await test('没有打开文档时返回空列表', async () => {
  const res = await call('/api/connector/pane/documents', { body: { threadId: T1 } });
  const body = await res.json();
  assert.equal(body.ok, true);
  assert.equal(body.count, 0);
  assert.deepEqual(body.documents, []);
});

await test('列出文档并带中文主机名', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  addSession(office, 'S2', 'excel', '报表.xlsx');
  const res = await call('/api/connector/pane/documents', { body: { threadId: T1 } });
  const body = await res.json();
  assert.equal(body.count, 2);
  const labels = body.documents.map((d) => d.hostLabel).sort();
  assert.deepEqual(labels, ['Excel', 'WPS 表格']);
  assert.equal(body.documents.every((d) => d.boundToThisThread === false), true);
});

await test('没给对话号时返回 400 而不是静默绑错', async () => {
  const res = await call('/api/connector/pane/documents', { body: {} });
  assert.equal(res.status, 400);
  const body = await res.json();
  assert.equal(body.ok, false);
  assert.equal(body.error.code, 'NO_THREAD');
});

await test('DSH 安全检查拒绝时原样返回状态码', async () => {
  const res = await call('/api/connector/pane/documents', { body: { threadId: T1 }, admit: () => 403 });
  assert.equal(res.status, 403);
  const body = await res.json();
  assert.equal(body.error.code, 'FORBIDDEN');
});

console.log('绑定');

await test('绑定指定文档', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  const res = await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  const body = await res.json();
  assert.equal(body.ok, true);
  assert.equal(body.sessionId, 'S1');
  assert.equal(body.documentName, '预算表.xlsx');
  assert.equal(body.hostLabel, 'WPS 表格');
});

await test('绑定后列表标出已绑定', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  addSession(office, 'S2', 'excel', '报表.xlsx');
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  const res = await call('/api/connector/pane/documents', { body: { threadId: T1 } });
  const body = await res.json();
  const s1 = body.documents.find((d) => d.sessionId === 'S1');
  const s2 = body.documents.find((d) => d.sessionId === 'S2');
  assert.equal(s1.boundToThisThread, true);
  assert.equal(s2.boundToThisThread, false);
});

await test('同一对话换绑会清掉旧文档', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  addSession(office, 'S2', 'excel', '报表.xlsx');
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  const res = await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S2' } });
  const body = await res.json();
  assert.equal(body.sessionId, 'S2');
  assert.deepEqual(body.clearedFrom, ['预算表.xlsx']);
  const list = await (await call('/api/connector/pane/documents', { body: { threadId: T1 } })).json();
  assert.equal(list.documents.find((d) => d.sessionId === 'S1').boundToThisThread, false);
  assert.equal(list.documents.find((d) => d.sessionId === 'S2').boundToThisThread, true);
});

await test('两个对话各绑各的，互不影响', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  addSession(office, 'S2', 'excel', '报表.xlsx');
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  await call('/api/connector/pane/bind', { body: { threadId: T2, sessionId: 'S2' } });
  const l1 = await (await call('/api/connector/pane/documents', { body: { threadId: T1 } })).json();
  const l2 = await (await call('/api/connector/pane/documents', { body: { threadId: T2 } })).json();
  assert.equal(l1.documents.find((d) => d.sessionId === 'S1').boundToThisThread, true);
  assert.equal(l1.documents.find((d) => d.sessionId === 'S2').boundToThisThread, false);
  assert.equal(l2.documents.find((d) => d.sessionId === 'S2').boundToThisThread, true);
});

await test('只开一个文档时省略 sessionId 自动选中', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  const res = await call('/api/connector/pane/bind', { body: { threadId: T1 } });
  const body = await res.json();
  assert.equal(body.ok, true);
  assert.equal(body.sessionId, 'S1');
});

await test('绑定不在线的文档返回 404', async () => {
  const res = await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'NOPE' } });
  assert.equal(res.status, 404);
  const body = await res.json();
  assert.equal(body.error.code, 'SESSION_NOT_ONLINE');
});

await test('没有文档时绑定返回 409', async () => {
  const res = await call('/api/connector/pane/bind', { body: { threadId: T1 } });
  assert.equal(res.status, 409);
  const body = await res.json();
  assert.equal(body.error.code, 'NO_DOCUMENT_OPEN');
});

await test('多个文档时省略 sessionId 返回 409 并列出候选', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  addSession(office, 'S2', 'excel', '报表.xlsx');
  const res = await call('/api/connector/pane/bind', { body: { threadId: T1 } });
  assert.equal(res.status, 409);
  const body = await res.json();
  assert.equal(body.error.code, 'AMBIGUOUS_DOCUMENT');
  assert.equal(body.error.details.documents.length, 2);
});

console.log('解绑');

await test('解绑后列表不再标已绑定', async () => {
  addSession(wps, 'S1', 'et', '预算表.xlsx');
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  const res = await call('/api/connector/pane/unbind', { body: { threadId: T1 } });
  const body = await res.json();
  assert.equal(body.ok, true);
  assert.equal(body.count, 1);
  const list = await (await call('/api/connector/pane/documents', { body: { threadId: T1 } })).json();
  assert.equal(list.documents[0].boundToThisThread, false);
});

await test('没有绑定时解绑返回 0 条而不是报错', async () => {
  const res = await call('/api/connector/pane/unbind', { body: { threadId: T1 } });
  const body = await res.json();
  assert.equal(body.ok, true);
  assert.equal(body.count, 0);
});

console.log('未知路径');

await test('未知面板接口返回 404', async () => {
  const res = await call('/api/connector/pane/nope', { body: {} });
  assert.equal(res.status, 404);
  const body = await res.json();
  assert.equal(body.error.code, 'NOT_FOUND');
});

console.log('一键配置');
// 配置读写用假实现顶替：真实现会写证书、Office 清单、WPS 注册，
// 测试里不能碰本机真实位置。写入逻辑本身由 test/setup.test.mjs 在临时主目录里覆盖。

const setupCall = (path, { method = 'POST', body = {}, setup } = {}) => handlePaneFetch(
  new Request(`http://127.0.0.1${path}`, {
    method,
    headers: { 'content-type': 'application/json' },
    body: method === 'GET' ? undefined : JSON.stringify(body),
  }),
  { state: {}, setup },
);

const fakeStatus = (over = {}) => ({
  certificate: { state: 'ready', reason: null, ...(over.certificate || {}) },
  office: over.office || [{ dir: '/x', installed: true }, { dir: '/y', installed: true }],
  wps: { publishExists: true, authExists: true, registered: true, ...(over.wps || {}) },
});

await test('检查接口：三项都到位时 ready 为 true', async () => {
  const res = await setupCall('/api/connector/pane/setup/check', {
    method: 'GET', setup: { inspectSetup: async () => fakeStatus() },
  });
  assert.equal(res.status, 200);
  const body = await res.json();
  assert.equal(body.ready, true);
  assert.equal(body.certificate.ok, true);
  assert.equal(body.certificate.needsTrust, false);
  assert.equal(body.office.ok, true);
  assert.equal(body.wps.ok, true);
});

await test('检查接口：证书存在但系统不认时 needsTrust 为 true', async () => {
  const res = await setupCall('/api/connector/pane/setup/check', {
    method: 'GET',
    setup: { inspectSetup: async () => fakeStatus({ certificate: { state: 'untrusted', reason: '系统尚未信任该证书' } }) },
  });
  const body = await res.json();
  assert.equal(body.ready, false);
  assert.equal(body.certificate.ok, false);
  // untrusted 不等于证书坏了，面板要区分这两件事，给不同的说法
  assert.equal(body.certificate.needsTrust, true);
  assert.equal(body.certificate.reason, '系统尚未信任该证书');
});

await test('检查接口：Office 只装了一半时 ready 为 false 并报出比例', async () => {
  const res = await setupCall('/api/connector/pane/setup/check', {
    method: 'GET',
    setup: { inspectSetup: async () => fakeStatus({ office: [{ dir: '/x', installed: true }, { dir: '/y', installed: false }] }) },
  });
  const body = await res.json();
  assert.equal(body.ready, false);
  assert.equal(body.office.installed, 1);
  assert.equal(body.office.total, 2);
  assert.equal(body.office.ok, false);
});

await test('检查接口：WPS 没注册时 ready 为 false', async () => {
  const res = await setupCall('/api/connector/pane/setup/check', {
    method: 'GET', setup: { inspectSetup: async () => fakeStatus({ wps: { registered: false } }) },
  });
  const body = await res.json();
  assert.equal(body.ready, false);
  assert.equal(body.wps.ok, false);
});

await test('检查接口只读：不调用执行函数', async () => {
  let ran = false;
  const res = await setupCall('/api/connector/pane/setup/check', {
    method: 'GET',
    setup: { inspectSetup: async () => fakeStatus(), runSetup: async () => { ran = true; return {}; } },
  });
  assert.equal(res.status, 200);
  assert.equal(ran, false, '检查接口不应该触发任何写入');
});

await test('执行接口：dryRun 透传，manual 原样返回', async () => {
  let seen = null;
  const res = await setupCall('/api/connector/pane/setup/run', {
    body: { dryRun: true },
    setup: {
      loadManifestText: async () => '<OfficeApp><Id>ABC</Id></OfficeApp>',
      inspectSetup: async () => fakeStatus(),
      runSetup: async (opts) => {
        seen = opts;
        return { ok: true, dryRun: opts.dryRun, steps: [{ step: '证书', changed: false, note: '检查完成' }], manual: ['打开 Excel 点信任'] };
      },
    },
  });
  assert.equal(res.status, 200);
  const body = await res.json();
  assert.equal(seen.dryRun, true, 'dryRun 要原样传给后端');
  assert.equal(body.dryRun, true);
  assert.deepEqual(body.manual, ['打开 Excel 点信任']);
  // 执行完要带上最新状态，面板不用再单独查一次
  assert.equal(body.summary.ready, true);
});

await test('执行接口：清单读不到时返回 500 且不执行', async () => {
  let ran = false;
  const res = await setupCall('/api/connector/pane/setup/run', {
    body: {},
    setup: {
      loadManifestText: async () => null,
      inspectSetup: async () => fakeStatus(),
      runSetup: async () => { ran = true; return {}; },
    },
  });
  assert.equal(res.status, 500);
  const body = await res.json();
  assert.equal(body.error.code, 'MANIFEST_MISSING');
  assert.equal(ran, false, '没有清单就不该去写任何东西');
});

await test('执行接口：把配置地址原样传给后端', async () => {
  let seen = null;
  await handlePaneFetch(
    new Request('http://127.0.0.1/api/connector/pane/setup/run', {
      method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({}),
    }),
    {
      state: {},
      config: { officeBaseUrl: 'https://localhost:49999', wpsAddinUrl: 'http://127.0.0.1:3888' },
      setup: {
        loadManifestText: async () => '<Id>ABC</Id>',
        inspectSetup: async () => fakeStatus(),
        runSetup: async (opts) => { seen = opts; return { ok: true, steps: [], manual: [] }; },
      },
    },
  );
  assert.equal(seen.officeBaseUrl, 'https://localhost:49999');
  assert.equal(seen.wpsAddinUrl, 'http://127.0.0.1:3888');
  assert.equal(seen.dryRun, false);
});

await test('执行接口：写状态里的 lastSetupAt / lastSetupOk', async () => {
  const state = {};
  await handlePaneFetch(
    new Request('http://127.0.0.1/api/connector/pane/setup/run', {
      method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({}),
    }),
    {
      state,
      setup: {
        loadManifestText: async () => '<Id>ABC</Id>',
        inspectSetup: async () => fakeStatus(),
        runSetup: async () => ({ ok: false, steps: [{ step: '证书', ok: false, note: '生成失败' }], manual: [] }),
      },
    },
  );
  assert.ok(state.lastSetupAt, '要记下执行时间');
  assert.equal(state.lastSetupOk, false, '失败要如实记为 false');
});

await test('配置接口同样过 DSH 安全检查', async () => {
  const res = await handlePaneFetch(
    new Request('http://127.0.0.1/api/connector/pane/setup/run', {
      method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({}),
    }),
    {
      admit: () => 403,
      state: {},
      setup: {
        loadManifestText: async () => '<Id>ABC</Id>',
        inspectSetup: async () => fakeStatus(),
        runSetup: async () => { throw new Error('不该被执行'); },
      },
    },
  );
  assert.equal(res.status, 403);
  const body = await res.json();
  assert.equal(body.error.code, 'FORBIDDEN');
});

console.log(`\n${failures.length ? '有失败' : '全部通过'}（${passed} 项）`);
wps.server.close();
office.server.close();
process.exit(failures.length ? 1 : 0);
