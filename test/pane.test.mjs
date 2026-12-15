// 面板接口的离线测试：不依赖 DSH、不占端口、不碰本机真实数据。
//
// 面板接口和 DSH 同源，不需要加载项那套握手标识，所以这里直接调 handlePaneFetch。
// 文档列表、绑定、解绑都走插件自己的会话库，测试里直接往库里塞会话（registerSession），
// 不再起假后台。绑定落盘的文件由 WPS_CONNECTOR_RUNTIME_ROOT 指到临时目录。
import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

// 必须在 import 任何会话/绑定模块之前设好：绑定文件路径在模块顶层就求值了。
const runtimeRoot = await mkdtemp(join(tmpdir(), 'cs-pane-'));
process.env.WPS_CONNECTOR_RUNTIME_ROOT = runtimeRoot;

const { handlePaneFetch, PANE_ROUTES } = await import('../paneRoutes.js');
const routes = await import('../routes.js');
const sessionStore = await import('../sessionStore.js');
const { bindDocument } = await import('../bindTools.js');

const store = routes._store;

function reset() {
  store.sessions.clear();
  store.commands.clear();
  store.bindings = { bindings: [] };
  store.agentProviderState = { version: 1, threads: {} };
}

/**
 * 往会话库里塞一个在线文档。
 * host 先过一遍 normalizeHost：加载项上报的 'Excel'/'Word' 会归一成 et/wpp，
 * 这里按插件真实行为走，免得断言建立在不会发生的输入上。
 */
function addSession(sessionId, host, documentName, { stale = false } = {}) {
  const session = sessionStore.registerSession(store, {
    sessionId, host, documentName, documentKey: `/tmp/${sessionId}`,
  });
  if (stale) session.lastSeenAt = new Date(Date.now() - 120000).toISOString();
  return session;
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

// 面板状态里的端口字段由 index.js 维护，这里按"插件自己的两个端口都就绪"给一份默认状态；
// 需要验证端口没起来时，单独传 fixedPortError / httpsPortError。
const readyState = () => ({
  startedAt: '2026-01-01T00:00:00.000Z',
  fixedPort: 40260,
  httpsPort: 40261,
  documentToolCount: 27,
});

const call = (path, { method = 'POST', body = {}, admit, state } = {}) => handlePaneFetch(
  new Request(`http://127.0.0.1${path}`, {
    method,
    headers: { 'content-type': 'application/json' },
    body: method === 'GET' ? undefined : JSON.stringify(body),
  }),
  { admit, state: state || readyState(), dshContext: { workspaceRegistry: { list: () => [{ id: 'project-1', title: '测试项目', path: '/tmp/project', sessionIds: [T1, T2] }] }, sessionController: { list: async () => ({ items: [{ sessionId: T1, projections: { values: { title: '测试对话' } } }, { sessionId: T2 }] }) } } },
);

console.log('路由清单');

await test('面板接口清单固定为十条', () => {
  assert.deepEqual(PANE_ROUTES, [
    ['pane/status', ['GET']],
    ['pane/documents', ['POST']],
    ['pane/bindings', ['POST']],
    ['pane/bind', ['POST']],
    ['pane/unbind', ['POST']],
    ['pane/setup/check', ['GET']],
    ['pane/setup/run', ['POST']],
    ['pane/setup/trust', ['POST']],
    ['pane/wps-setup/check', ['GET']],
    ['pane/wps-setup/run', ['POST']],
  ]);
});

console.log('状态');

await test('状态接口报插件自己的两个端口', async () => {
  const res = await call('/api/connector/pane/status', { method: 'GET' });
  assert.equal(res.status, 200);
  const body = await res.json();
  assert.equal(body.ok, true);
  assert.equal(body.plugin, 'connector-suite-dsh');
  assert.equal(body.fixedPort, 40260);
  assert.equal(body.documentToolCount, 27);
  assert.equal(body.bridges.length, 2);
  assert.deepEqual(body.bridges.map((b) => b.id), ['wps', 'office']);
  assert.equal(body.bridges[0].url, 'http://127.0.0.1:40260');
  assert.equal(body.bridges[1].url, 'https://localhost:40261');
  assert.equal(body.bridges.every((b) => b.reachable === true), true);
});

await test('端口没起来时状态接口仍返回，reachable 为 false', async () => {
  const res = await call('/api/connector/pane/status', {
    method: 'GET',
    state: { ...readyState(), fixedPortError: 'EADDRINUSE' },
  });
  const body = await res.json();
  assert.equal(body.ok, true);
  const wps = body.bridges.find((b) => b.id === 'wps');
  const office = body.bridges.find((b) => b.id === 'office');
  assert.equal(wps.reachable, false);
  assert.equal(wps.error, 'EADDRINUSE');
  // https 那边没报错，就该是绿的，不能被 http 的失败连坐。
  assert.equal(office.reachable, true);
});

await test('端口还没分配时不谎报就绪', async () => {
  const res = await call('/api/connector/pane/status', {
    method: 'GET',
    state: { startedAt: '2026-01-01T00:00:00.000Z', documentToolCount: 0 },
  });
  const body = await res.json();
  assert.equal(body.ok, true);
  assert.equal(body.bridges.every((b) => b.reachable === false), true);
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
  addSession('S1', 'et', '预算表.xlsx');
  addSession('S2', 'wpp', '合同.docx');
  const res = await call('/api/connector/pane/documents', { body: { threadId: T1 } });
  const body = await res.json();
  assert.equal(body.count, 2);
  const labels = body.documents.map((d) => d.hostLabel).sort();
  assert.deepEqual(labels, ['WPS 文字', 'WPS 表格']);
  assert.equal(body.documents.every((d) => d.boundToThisThread === false), true);
});

await test('心跳过期的文档不出现在列表里', async () => {
  addSession('S1', 'et', '预算表.xlsx', { stale: true });
  addSession('S2', 'et', '在用.xlsx');
  const res = await call('/api/connector/pane/documents', { body: { threadId: T1 } });
  const body = await res.json();
  assert.equal(body.count, 1);
  assert.equal(body.documents[0].sessionId, 'S2');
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

console.log('面板身份和写入边界');

await test('目录解析确认当前对话及其项目', async () => {
  const res = await call('/api/connector/pane/documents', { body: { threadId: T1 } });
  const body = await res.json();
  assert.equal(body.identity.projectId, 'project-1');
  assert.equal(body.identity.projectName, '测试项目');
  assert.equal(body.identity.threadTitle, '测试对话');
  assert.equal(body.identity.source, 'pane-request+catalog');
  assert.equal(body.identity.trusted, true);
});

await test('面板文档列表按当前对话标出各文档的归属', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  addSession('S2', 'wpp', '合同.docx');
  await bindDocument({ threadId: T1, sessionId: 'S1', identity: { threadId: T1, projectId: 'project-1', projectPath: '/tmp/project' } });
  await bindDocument({ threadId: T2, sessionId: 'S2', identity: { threadId: T2, projectId: 'project-1', projectPath: '/tmp/project' } });
  const body = await (await call('/api/connector/pane/documents', { body: { threadId: T1 } })).json();
  assert.equal(body.documents.find(d => d.sessionId === 'S1').claimedOwnership, 'this-claimed-thread');
  assert.equal(body.documents.find(d => d.sessionId === 'S1').boundToThisThread, true);
  assert.equal(body.documents.find(d => d.sessionId === 'S2').claimedOwnership, 'other-thread');
  assert.equal(body.documents.find(d => d.sessionId === 'S2').boundToThisThread, false);
});

await test('未找到的对话不得解析或返回文档', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  const res = await call('/api/connector/pane/documents', { body: { threadId: 'unknown' } });
  assert.equal(res.status, 409);
  assert.equal((await res.json()).error.code, 'THREAD_NOT_FOUND');
});

console.log('面板绑定和解绑');

await test('面板可以绑定文档，重复点击绑定同一个文档不会报错', async () => {
  const session = addSession('S1', 'et', '预算表.xlsx');
  const res = await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  assert.equal(res.status, 200);
  const body = await res.json();
  assert.equal(body.ok, true);
  assert.equal(body.documentName, '预算表.xlsx');
  assert.equal(body.boundCount, 1);
  const again = await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  assert.equal(again.status, 200);
  assert.equal(session.binding.threadId, T1);
});

await test('面板按当前对话隔离绑定，其他对话占用的文档不能绑', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await call('/api/connector/pane/bind', { body: { threadId: T2, sessionId: 'S1' } });
  const res = await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  assert.equal(res.status, 409);
  assert.equal((await res.json()).error.code, 'DOCUMENT_BINDING_OCCUPIED');
  const body = await (await call('/api/connector/pane/documents', { body: { threadId: T1 } })).json();
  assert.equal(body.documents[0].claimedOwnership, 'other-thread');
});

await test('面板解绑只解除当前对话的绑定，解绑未绑定文档报错', async () => {
  const s1 = addSession('S1', 'et', '预算表.xlsx');
  const s2 = addSession('S2', 'wpp', '合同.docx');
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S2' } });
  const one = await call('/api/connector/pane/unbind', { body: { threadId: T1, sessionId: 'S1' } });
  assert.equal(one.status, 200);
  const body = await one.json();
  assert.deepEqual(body.cleared.map((x) => x.sessionId), ['S1']);
  const list = await (await call('/api/connector/pane/documents', { body: { threadId: T1 } })).json();
  assert.equal(list.documents.find(d => d.sessionId === 'S1').claimedOwnership, 'unbound');
  assert.equal(list.documents.find(d => d.sessionId === 'S2').claimedOwnership, 'this-claimed-thread');
  const miss = await call('/api/connector/pane/unbind', { body: { threadId: T1, sessionId: 'S1' } });
  assert.equal(miss.status, 409);
  assert.equal((await miss.json()).error.code, 'SESSION_NOT_BOUND');
  // T2 从未绑定 S1，不能替别的对话解绑。
  const other = await call('/api/connector/pane/unbind', { body: { threadId: T2, sessionId: 'S2' } });
  assert.equal(other.status, 409);
  assert.equal(s1.binding, null);
  assert.equal(s2.binding.threadId, T1);
});

await test('面板全部解绑只解除当前对话名下的文档', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  addSession('S2', 'wpp', '合同.docx');
  addSession('S3', 'et', '盘点表.xlsx');
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S2' } });
  await call('/api/connector/pane/bind', { body: { threadId: T2, sessionId: 'S3' } });
  const res = await call('/api/connector/pane/unbind', { body: { threadId: T1 } });
  assert.equal(res.status, 200);
  assert.deepEqual((await res.json()).cleared.map((x) => x.sessionId).sort(), ['S1', 'S2']);
  const list = await (await call('/api/connector/pane/documents', { body: { threadId: T1 } })).json();
  assert.equal(list.documents.find(d => d.sessionId === 'S3').claimedOwnership, 'other-thread');
});

await test('面板找不到的对话不能绑定', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  const res = await call('/api/connector/pane/bind', { body: { threadId: 'unknown', sessionId: 'S1' } });
  assert.equal(res.status, 409);
  assert.equal((await res.json()).error.code, 'THREAD_NOT_FOUND');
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
  { state: readyState(), setup },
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

await test('检查接口：清单存在但 HTTPS 未启动时不能报告就绪', async () => {
  const res = await handlePaneFetch(new Request('http://127.0.0.1/api/connector/pane/setup/check'), {
    state: { fixedPort: 40260, httpsPortError: 'ENOENT: no such file' },
    setup: { inspectSetup: async () => fakeStatus(), loadManifestText: async () => '<Id>ABC</Id>' },
  });
  const body = await res.json();
  assert.equal(body.ready, false);
  assert.equal(body.officeTarget.needsRestart, true);
});

await test('检查接口：证书存在但系统不认时 needsTrust 为 true', async () => {
  const res = await setupCall('/api/connector/pane/setup/check', {
    method: 'GET',
    setup: { inspectSetup: async () => fakeStatus({ certificate: { state: 'untrusted', reason: '系统尚未信任该证书', rootThumbprint: 'AABBCCDDEEFF00112233445566778899AABBCCDD' } }) },
  });
  const body = await res.json();
  assert.equal(body.ready, false);
  assert.equal(body.certificate.ok, false);
  // untrusted 不等于证书坏了，面板要区分这两件事，给不同的说法
  assert.equal(body.certificate.needsTrust, true);
  assert.equal(body.certificate.reason, '系统尚未信任该证书');
  // 面板要能把这个指纹原样显示给用户核验，再原样回传；没有它就不该给「信任根证书」按钮。
  assert.equal(body.certificate.rootThumbprint, 'AABBCCDDEEFF00112233445566778899AABBCCDD');
});

await test('检查接口：拿不到根证书指纹时如实返回 null，不编造', async () => {
  const res = await setupCall('/api/connector/pane/setup/check', {
    method: 'GET',
    setup: { inspectSetup: async () => fakeStatus({ certificate: { state: 'untrusted', reason: '没读到指纹' } }) },
  });
  const body = await res.json();
  assert.equal(body.certificate.needsTrust, true);
  assert.equal(body.certificate.rootThumbprint, null);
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

await test('检查接口：WPS 已注册但组件这次没加载时 needsRestart 为 true', async () => {
  const res = await setupCall('/api/connector/pane/setup/check', {
    method: 'GET',
    setup: { inspectSetup: async () => fakeStatus({ wps: { registered: true, loaded: { wps: true, et: false } } }) },
  });
  const body = await res.json();
  // 注册成立不等于这次启动真的加载了：面板要给「重启 WPS」这一步，而不是笼统报「已注册」。
  assert.equal(body.wps.ok, true);
  assert.equal(body.wps.needsRestart, true);
});

await test('检查接口：WPS 两个组件都加载了时 needsRestart 为 false', async () => {
  const res = await setupCall('/api/connector/pane/setup/check', {
    method: 'GET',
    setup: { inspectSetup: async () => fakeStatus({ wps: { registered: true, loaded: { wps: true, et: true } } }) },
  });
  const body = await res.json();
  assert.equal(body.wps.needsRestart, false);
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
      state: { fixedPort: 3888, httpsPort: 40261 },
      config: { officeBaseUrl: 'https://localhost:40261', wpsAddinUrl: 'http://127.0.0.1:3888' },
      setup: {
        loadManifestText: async () => '<Id>ABC</Id>',
        inspectSetup: async () => fakeStatus(),
        runSetup: async (opts) => { seen = opts; return { ok: true, steps: [], manual: [] }; },
      },
    },
  );
  assert.equal(seen.officeBaseUrl, 'https://localhost:40261');
  assert.equal(seen.wpsAddinUrl, 'http://127.0.0.1:3888');
  assert.equal(seen.dryRun, false);
});

await test('执行接口：写状态里的 lastSetupAt / lastSetupOk', async () => {
  const state = { fixedPort: 40260, httpsPort: 40261 };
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

console.log('HTTPS 监听重试');

await test('执行接口：非 dryRun 之后在进程内重试 HTTPS 监听，并把结果带回来', async () => {
  let retried = 0;
  const res = await handlePaneFetch(
    new Request('http://127.0.0.1/api/connector/pane/setup/run', {
      method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({}),
    }),
    {
      state: { fixedPort: 40260, httpsPort: 40261, retryHttps: async () => { retried += 1; return { ok: true, port: 40261 }; } },
      setup: {
        loadManifestText: async () => '<Id>ABC</Id>',
        inspectSetup: async () => fakeStatus(),
        runSetup: async () => ({ ok: true, steps: [{ step: '证书', changed: true, note: '已生成' }], manual: [] }),
      },
    },
  );
  assert.equal(res.status, 200);
  const body = await res.json();
  assert.equal(retried, 1, '配置写完之后要重试一次监听，否则用户必须重启插件');
  assert.deepEqual(body.httpsRetry, { ok: true, port: 40261 });
});

await test('执行接口：dryRun 不重试监听（预览不碰任何监听状态）', async () => {
  let retried = 0;
  await handlePaneFetch(
    new Request('http://127.0.0.1/api/connector/pane/setup/run', {
      method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ dryRun: true }),
    }),
    {
      state: { fixedPort: 40260, httpsPort: 40261, retryHttps: async () => { retried += 1; return { ok: true }; } },
      setup: {
        loadManifestText: async () => '<Id>ABC</Id>',
        inspectSetup: async () => fakeStatus(),
        runSetup: async () => ({ ok: true, dryRun: true, steps: [], manual: [] }),
      },
    },
  );
  assert.equal(retried, 0);
});

await test('执行接口：监听重试抛错不能把整份配置结果吃掉', async () => {
  const res = await handlePaneFetch(
    new Request('http://127.0.0.1/api/connector/pane/setup/run', {
      method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({}),
    }),
    {
      state: { fixedPort: 40260, httpsPort: 40261, retryHttps: async () => { throw new Error('EADDRINUSE'); } },
      setup: {
        loadManifestText: async () => '<Id>ABC</Id>',
        inspectSetup: async () => fakeStatus(),
        runSetup: async () => ({ ok: true, steps: [], manual: ['还差一步'] }),
      },
    },
  );
  assert.equal(res.status, 200);
  const body = await res.json();
  assert.equal(body.httpsRetry.ok, false);
  assert.match(body.httpsRetry.reason, /EADDRINUSE/);
  // 配置本身写成了，结果和手工步骤必须还在，面板才说得出下一步。
  assert.deepEqual(body.manual, ['还差一步']);
});

console.log('信任根证书');

const trustCall = (body, { state, setup } = {}) => handlePaneFetch(
  new Request('http://127.0.0.1/api/connector/pane/setup/trust', {
    method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body),
  }),
  { state: state || readyState(), setup },
);

await test('信任接口：指纹原样传给后端，并在信任后重试监听', async () => {
  let seen = null;
  let retried = 0;
  const res = await trustCall(
    { thumbprint: 'AABBCCDDEEFF00112233445566778899AABBCCDD' },
    {
      state: { fixedPort: 40260, httpsPort: null, retryHttps: async () => { retried += 1; return { ok: true, port: 40261 }; } },
      setup: {
        loadManifestText: async () => '<Id>ABC</Id>',
        inspectSetup: async () => fakeStatus(),
        trustRootCert: async (opts) => { seen = opts; return { ok: true, method: 'current-user-root', alreadyTrusted: false }; },
      },
    },
  );
  assert.equal(res.status, 200);
  const body = await res.json();
  assert.equal(seen.thumbprint, 'AABBCCDDEEFF00112233445566778899AABBCCDD', '指纹必须原样回传，不能被面板或路由改写');
  assert.equal(body.ok, true);
  assert.equal(retried, 1, '信任之后证书链才完整，监听要重试一次');
  assert.equal(body.summary.certificate.ok, true);
});

await test('信任接口：写失败时如实返回原因，且不重试监听', async () => {
  let retried = 0;
  const res = await trustCall(
    { thumbprint: 'AABBCCDDEEFF00112233445566778899AABBCCDD' },
    {
      state: { fixedPort: 40260, httpsPort: 40261, retryHttps: async () => { retried += 1; return { ok: true }; } },
      setup: {
        loadManifestText: async () => '<Id>ABC</Id>',
        inspectSetup: async () => fakeStatus({ certificate: { state: 'untrusted', reason: '没写成' } }),
        trustRootCert: async () => ({ ok: false, reason: '写入 CurrentUser\\Root 失败', needsAdmin: false }),
      },
    },
  );
  const body = await res.json();
  assert.equal(body.ok, false);
  assert.match(body.reason, /CurrentUser/);
  assert.equal(retried, 0, '没写成就别重试监听');
  assert.equal(body.summary.certificate.needsTrust, true);
});

await test('信任接口：没给指纹就不许动根存储', async () => {
  let called = false;
  const res = await trustCall(
    {},
    {
      setup: {
        loadManifestText: async () => '<Id>ABC</Id>',
        inspectSetup: async () => fakeStatus(),
        trustRootCert: async () => { called = true; return { ok: true }; },
      },
    },
  );
  // 面板没给指纹时后端自己也该拒绝；这里只断言「路由没有替调用方补一个指纹」。
  const body = await res.json();
  assert.equal(typeof body.ok, 'boolean');
  assert.equal(called, false, '路由不该自己生成指纹去信任');
});

await test('信任接口同样过 DSH 安全检查', async () => {
  const res = await handlePaneFetch(
    new Request('http://127.0.0.1/api/connector/pane/setup/trust', {
      method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ thumbprint: 'AABBCCDDEEFF00112233445566778899AABBCCDD' }),
    }),
    {
      admit: () => 403,
      state: {},
      setup: {
        loadManifestText: async () => '<Id>ABC</Id>',
        inspectSetup: async () => fakeStatus(),
        trustRootCert: async () => { throw new Error('不该被执行'); },
      },
    },
  );
  assert.equal(res.status, 403);
  assert.equal((await res.json()).error.code, 'FORBIDDEN');
});

await test('信任接口：清单读不到也要能信任（信任与 Office 清单无关）', async () => {
  const res = await trustCall(
    { thumbprint: 'AABBCCDDEEFF00112233445566778899AABBCCDD' },
    {
      setup: {
        loadManifestText: async () => { throw new Error('清单文件不存在'); },
        inspectSetup: async () => fakeStatus(),
        trustRootCert: async () => ({ ok: true, method: 'current-user-root', alreadyTrusted: true }),
      },
    },
  );
  assert.equal(res.status, 200);
  const body = await res.json();
  assert.equal(body.ok, true);
  assert.equal(body.alreadyTrusted, true);
});

console.log('WPS 专用配置');

// 陷阱 mock：WPS 路由不得读取 Office 清单，也不得按全量 scope 检查或执行。
function wpsOnlySetup({ registered = true, calls = [], dryRun = true } = {}) {
  return {
    loadManifestText: async () => { throw new Error('WPS 不应加载 Office manifest'); },
    inspectSetup: async (opts) => {
      assert.deepEqual(opts, { scope: 'wps', wpsAddinUrl: 'http://127.0.0.1:3888' });
      calls.push('inspect');
      return {
        wps: { registered },
        get certificate() { throw new Error('WPS 不应读取证书状态'); },
        get office() { throw new Error('WPS 不应读取 Office 状态'); },
      };
    },
    runSetup: async (opts) => {
      assert.deepEqual(opts, { scope: 'wps', wpsAddinUrl: 'http://127.0.0.1:3888', dryRun });
      calls.push('run');
      return { ok: true, dryRun, steps: [], manual: [] };
    },
  };
}

await test('WPS 检查只检查 WPS，不加载清单或读取证书、Office', async () => {
  for (const registered of [true, false]) {
    const calls = [];
    const res = await handlePaneFetch(new Request('http://127.0.0.1/api/connector/pane/wps-setup/check'), {
      config: { wpsAddinUrl: 'http://127.0.0.1:3888' }, setup: wpsOnlySetup({ registered, calls }),
    });
    assert.equal(res.status, 200);
    assert.deepEqual(await res.json(), {
      ok: true,
      ready: registered,
      wps: { registered, ok: registered, loaded: { wps: false, et: false } },
    });
    assert.deepEqual(calls, ['inspect']);
  }
});

await test('WPS 执行仅传 WPS scope，不加载清单或操作证书、Office', async () => {
  const calls = [];
  const state = {};
  const res = await handlePaneFetch(new Request('http://127.0.0.1/api/connector/pane/wps-setup/run', {
    method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ dryRun: true }),
  }), {
    state, config: { officeBaseUrl: 'https://localhost:49999', wpsAddinUrl: 'http://127.0.0.1:3888' },
    setup: wpsOnlySetup({ calls }),
  });
  assert.equal(res.status, 200);
  const body = await res.json();
  assert.equal(body.dryRun, true);
  assert.deepEqual(body.summary, { ready: true });
  assert.deepEqual(calls, ['run', 'inspect']);
  assert.ok(state.lastSetupAt);
  assert.equal(state.lastSetupOk, true);
});

await test('WPS 执行在桥接端口未就绪或报错时拒绝且不调用后端', async () => {
  for (const state of [{}, { fixedPort: 40260, fixedPortError: 'EADDRINUSE' }]) {
    const calls = [];
    const res = await handlePaneFetch(new Request('http://127.0.0.1/api/connector/pane/wps-setup/run', {
      method: 'POST', headers: { 'content-type': 'application/json' }, body: '{}',
    }), { state, config: { wpsAddinUrl: 'http://127.0.0.1:3888' }, setup: wpsOnlySetup({ calls, dryRun: false }) });
    assert.equal(res.status, 409);
    assert.equal((await res.json()).error.code, 'WPS_BRIDGE_NOT_READY');
    assert.deepEqual(calls, []);
    assert.equal(state.lastSetupAt, undefined);
  }
});

await test('WPS 端口就绪时允许实际执行', async () => {
  const calls = [];
  const state = { fixedPort: 3888 };
  const res = await handlePaneFetch(new Request('http://127.0.0.1/api/connector/pane/wps-setup/run', {
    method: 'POST', headers: { 'content-type': 'application/json' }, body: '{}',
  }), { state, config: { wpsAddinUrl: 'http://127.0.0.1:3888' }, setup: wpsOnlySetup({ calls, dryRun: false }) });
  assert.equal(res.status, 200);
  assert.equal((await res.json()).dryRun, false);
  assert.deepEqual(calls, ['run', 'inspect']);
  assert.equal(state.lastSetupOk, true);
});

console.log('当前对话绑定总览');

await test('总览只列出当前对话名下的绑定，其他对话的不出现', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  addSession('S2', 'wpp', '合同.docx');
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  await call('/api/connector/pane/bind', { body: { threadId: T2, sessionId: 'S2' } });
  const res = await call('/api/connector/pane/bindings', { body: { threadId: T1 } });
  const body = await res.json();
  assert.equal(res.status, 200);
  assert.equal(body.ok, true);
  assert.equal(body.count, 1);
  assert.equal(body.bindings[0].sessionId, 'S1');
  assert.equal(body.bindings[0].documentName, '预算表.xlsx');
  assert.equal(body.bindings[0].threadTitle, '测试对话');
  assert.equal(body.bindings[0].projectName, '测试项目');
  assert.equal(body.bindings[0].online, true);
});

await test('文档关闭后总览仍列出该绑定，但标为未打开', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  store.sessions.get('S1').status = 'offline';
  const body = await (await call('/api/connector/pane/bindings', { body: { threadId: T1 } })).json();
  assert.equal(body.count, 1);
  assert.equal(body.bindings[0].online, false);
  assert.equal(body.bindings[0].sessionId, '');
  assert.equal(body.bindings[0].documentName, '');
  assert.equal(body.bindings[0].documentKey, '/tmp/S1');
});

await test('总览里可以解绑已经关闭的文档', async () => {
  // 另一个对话先绑一个别的文档，确认不会被误删。
  addSession('S0', 'et', '别人的.xlsx');
  await call('/api/connector/pane/bind', { body: { threadId: T2, sessionId: 'S0' } });
  addSession('S1', 'et', '预算表.xlsx');
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  store.sessions.get('S1').status = 'offline';
  // 没给会话号、只给文档身份：删掉当前对话对这个文档的绑定记录。
  const res = await call('/api/connector/pane/unbind', { body: { threadId: T1, documentKey: '/tmp/S1' } });
  assert.equal(res.status, 200);
  const result = await res.json();
  assert.equal(result.ok, true);
  assert.equal(result.count, 1);
  assert.equal(result.cleared[0].online, false);
  const after = await (await call('/api/connector/pane/bindings', { body: { threadId: T1 } })).json();
  assert.equal(after.count, 0);
  const others = await (await call('/api/connector/pane/bindings', { body: { threadId: T2 } })).json();
  assert.equal(others.count, 1);
  assert.equal(others.bindings[0].documentKey, '/tmp/S0');
  // 文档身份对不上、或属于别的对话时，不能删。
  const missing = await call('/api/connector/pane/unbind', { body: { threadId: T1, documentKey: '/tmp/S0' } });
  assert.equal(missing.status, 409);
  assert.equal((await missing.json()).error.code, 'SESSION_NOT_BOUND');
  assert.equal(others.count, 1);
});

await test('没有项目编号的旧记录不算在当前对话名下', async () => {
  addSession('S1', 'et', '旧表.xlsx');
  const session = store.sessions.get('S1');
  const { agentStateKey } = await import('../bindingStore.js');
  // 模拟新规则之前写下的记录：有对话号，没有项目编号。
  store.agentProviderState.threads[agentStateKey(session, 'deepseek')] = {
    threadId: T1, host: session.host, sessionId: 'S1', documentKey: session.documentKey, updatedAt: '2026-12-11T03:06:30.000Z',
  };
  const body = await (await call('/api/connector/pane/bindings', { body: { threadId: T1 } })).json();
  assert.equal(body.count, 0);
});

await test('总览只认 DSH 对话绑定，其他提供方的记录不出现', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  const session = store.sessions.get('S1');
  const { agentStateKey } = await import('../bindingStore.js');
  store.agentProviderState.threads[agentStateKey(session, 'codex')] = { threadId: 'codex-thread', updatedAt: '2026-12-11T00:00:00.000Z' };
  const body = await (await call('/api/connector/pane/bindings', { body: { threadId: T1 } })).json();
  assert.equal(body.count, 0);
});

await test('总览没给对话号时返回 400', async () => {
  const res = await call('/api/connector/pane/bindings', { body: {} });
  assert.equal(res.status, 400);
  assert.equal((await res.json()).error.code, 'NO_THREAD');
});

console.log('其他对话占用的文档');

await test('文档列表给出占用它的对话标题', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  const body = await (await call('/api/connector/pane/documents', { body: { threadId: T2 } })).json();
  const doc = body.documents.find((d) => d.sessionId === 'S1');
  assert.equal(doc.claimedOwnership, 'other-thread');
  // 测试目录里 T1 的标题是「测试对话」。
  assert.equal(doc.ownerThreadLabel, '测试对话');
});

await test('面板可以解除其他对话占用的绑定', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  const res = await call('/api/connector/pane/unbind', { body: { threadId: T2, sessionId: 'S1', releaseOccupied: true } });
  const body = await res.json();
  assert.equal(res.status, 200);
  assert.equal(body.released, true);
  // 解除后两边都查不到这条绑定。
  const forT1 = await (await call('/api/connector/pane/bindings', { body: { threadId: T1 } })).json();
  assert.equal(forT1.count, 0);
  const docs = await (await call('/api/connector/pane/documents', { body: { threadId: T2 } })).json();
  assert.equal(docs.documents.find((d) => d.sessionId === 'S1').claimedOwnership, 'unbound');
});

await test('没点「解除占用」时，面板不能解掉其他对话的绑定', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  const res = await call('/api/connector/pane/unbind', { body: { threadId: T2, sessionId: 'S1' } });
  assert.equal(res.status, 409);
  assert.equal((await res.json()).error.code, 'SESSION_NOT_BOUND');
  const forT1 = await (await call('/api/connector/pane/bindings', { body: { threadId: T1 } })).json();
  assert.equal(forT1.count, 1);
});

await test('面板可以把其他对话占用的文档改绑到当前对话', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  const res = await call('/api/connector/pane/bind', { body: { threadId: T2, sessionId: 'S1', takeOver: true } });
  assert.equal(res.status, 200);
  const forT2 = await (await call('/api/connector/pane/bindings', { body: { threadId: T2 } })).json();
  assert.equal(forT2.count, 1);
  const forT1 = await (await call('/api/connector/pane/bindings', { body: { threadId: T1 } })).json();
  assert.equal(forT1.count, 0);
});

await test('没点「改绑」时，面板不能接管其他对话的绑定', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await call('/api/connector/pane/bind', { body: { threadId: T1, sessionId: 'S1' } });
  const res = await call('/api/connector/pane/bind', { body: { threadId: T2, sessionId: 'S1' } });
  assert.equal(res.status, 409);
  assert.equal((await res.json()).error.code, 'DOCUMENT_BINDING_OCCUPIED');
});

await test('旧绑定：不点「重新绑定」不能接管，点了才能用当前对话重新绑定', async () => {
  addSession('S1', 'et', '工作簿(238).xlsx');
  const session = store.sessions.get('S1');
  const { agentStateKey, deepseekBindingStatus, savedAgentThread } = await import('../bindingStore.js');
  store.agentProviderState.threads[agentStateKey(session, 'deepseek')] = {
    threadId: T1, host: session.host, sessionId: 'S1', documentKey: session.documentKey, updatedAt: '2026-12-11T03:06:30.000Z',
  };
  // 列表里它是旧绑定，原来的对话号不外露。
  const list = await (await call('/api/connector/pane/documents', { body: { threadId: T2 } })).json();
  const doc = list.documents.find((d) => d.sessionId === 'S1');
  assert.equal(doc.claimedOwnership, 'legacy');
  assert.equal(doc.ownerThreadLabel, '');
  assert.doesNotMatch(JSON.stringify(list), new RegExp(T1));
  // 不带接管标志：仍然拒绝。
  const refused = await call('/api/connector/pane/bind', { body: { threadId: T2, sessionId: 'S1' } });
  assert.equal(refused.status, 409);
  assert.equal((await refused.json()).error.code, 'DOCUMENT_BINDING_OCCUPIED');
  // 面板明确点了「重新绑定」：用当前对话覆盖。
  const res = await call('/api/connector/pane/bind', { body: { threadId: T2, sessionId: 'S1', takeOver: true } });
  assert.equal(res.status, 200);
  assert.equal((await res.json()).ok, true);
  assert.equal(savedAgentThread(store, session, 'deepseek').threadId, T2);
  assert.equal(deepseekBindingStatus(store, session, { threadId: T2, projectId: 'project-1' }), 'this-thread');
});

console.log(`\n${failures.length ? '有失败' : '全部通过'}（${passed} 项）`);
await rm(runtimeRoot, { recursive: true, force: true });
process.exit(failures.length ? 1 : 0);
