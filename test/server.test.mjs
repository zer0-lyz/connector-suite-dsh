// 插件自己当加载项后台的四件事：静态文件、https 监听、握手标识、补齐接口。
// 不起真实端口：直接调 handleConnectorFetch / handleAddinStatic，用 WHATWG Request 造请求。
import assert from 'node:assert/strict';
import { readFileSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { resolve, join } from 'node:path';

// routes/bindingStore capture paths during import: never run these tests against
// a user's real bindings or provider state, even when environment overrides exist.
const testRoot = mkdtempSync(join(tmpdir(), 'connector-server-test-'));
process.env.WPS_CONNECTOR_RUNTIME_ROOT = testRoot;
process.env.WPS_CONNECTOR_BINDINGS_PATH = join(testRoot, 'bindings.json');
process.env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH = join(testRoot, 'provider-state.json');
process.env.CODEX_HOME = join(testRoot, 'codex');
const { handleConnectorFetch, listenFixedPortHttps, _store } = await import('../routes.js');
const { bindDocument, unbindDocument } = await import('../bindTools.js');
const identity = {threadId:'T-1',projectId:'P',projectName:'P',projectPath:'/p'};
const { handleAddinStatic, ASSETS_ROOT, resolveTarget } = await import('../addinStatic.js');

const ORIGIN = 'http://127.0.0.1:61344';
const results = [];
async function test(name, fn) {
  try {
    await fn();
    results.push({ name, ok: true });
  } catch (error) {
    results.push({ name, ok: false, error });
  }
}

// 每次用例前把会话清空，避免互相串状态。
function reset() {
  _store.sessions.clear();
  _store.commands.clear();
  _store.bindings = { bindings: [] };
  _store.agentProviderState = { version: 1, threads: {} };
}

async function handshakeToken() {
  const res = await handleConnectorFetch(new Request('http://127.0.0.1/api/handshake'), { origin: ORIGIN });
  const data = await res.json();
  assert.equal(res.status, 200);
  assert.equal(typeof data.token, 'string');
  return data.token;
}

/** 走接口层（固定端口原版路径），token 用 x-connector-token。 */
async function call(method, path, { body, token, headers = {} } = {}) {
  const request = new Request(`http://127.0.0.1${path}`, {
    method,
    headers: {
      'content-type': 'application/json',
      ...(token ? { 'x-connector-token': token } : {}),
      ...headers,
    },
    body: body === undefined ? undefined : JSON.stringify(body),
  });
  const res = await handleConnectorFetch(request, { origin: ORIGIN });
  const text = await res.text();
  let data = null;
  try { data = text ? JSON.parse(text) : null; } catch { data = text; }
  return { status: res.status, data, headers: res.headers };
}

async function register(token, extra = {}) {
  const res = await call('POST', '/api/sessions/register', {
    token,
    // 必须是可信文档标识（绝对路径 / URL / runtime 键），否则 provider 绑定会被
    // bindingStore.trustedDocumentIdentity 拒绝（409 DOCUMENT_IDENTITY_REQUIRED）。
    body: { host: 'et', documentName: '测试表.xlsx', documentKey: '/tmp/doc-test-1.xlsx', ...extra },
  });
  assert.equal(res.status, 200);
  return res;
}

// ── 1. 静态文件服务 ─────────────────────────────────────────────────────
await test('静态：WPS 根路径给 runtime.html，index.html 带 ?doc= 给 pane.html', async () => {
  const runtime = await handleAddinStatic(new Request('http://127.0.0.1/'));
  assert.equal(runtime.status, 200);
  assert.match(runtime.headers.get('content-type'), /text\/html/);
  const runtimeText = await runtime.text();
  assert.equal(runtimeText, readFileSync(resolve(ASSETS_ROOT, 'wps-addin/runtime.html'), 'utf8'));

  for (const query of ['?doc=abc', '?session=S1', '?view=agent']) {
    const pane = await handleAddinStatic(new Request(`http://127.0.0.1/index.html${query}`));
    assert.equal(pane.status, 200, query);
    const paneText = await pane.text();
    assert.equal(paneText, readFileSync(resolve(ASSETS_ROOT, 'wps-addin/pane.html'), 'utf8'), query);
    assert.notEqual(paneText, runtimeText, `${query} 不能返回 runtime.html`);
  }

  // 不带那三个查询串时 index.html 必须是 runtime.html
  const bare = await handleAddinStatic(new Request('http://127.0.0.1/index.html'));
  assert.equal(await bare.text(), runtimeText);
});

await test('静态：跨目录别名 /shared/table-format-panel.js 与 /sourceFileMatcher.js 能取到', async () => {
  const panel = await handleAddinStatic(new Request('http://127.0.0.1/shared/table-format-panel.js'));
  assert.equal(panel.status, 200);
  assert.match(panel.headers.get('content-type'), /javascript/);
  assert.equal(await panel.text(), readFileSync(resolve(ASSETS_ROOT, 'shared/tableFormatPanel.js'), 'utf8'));

  const matcher = await handleAddinStatic(new Request('http://127.0.0.1/sourceFileMatcher.js'));
  assert.equal(matcher.status, 200);
  assert.equal(await matcher.text(), readFileSync(resolve(ASSETS_ROOT, 'shared/sourceFileMatcher.js'), 'utf8'));
});

await test('静态：Office 侧 /addin/** 别名与图标能取到', async () => {
  const html = await handleAddinStatic(new Request('http://127.0.0.1/addin/taskpane.html?tab=agent&v=1'));
  assert.equal(html.status, 200);
  assert.equal(await html.text(), readFileSync(resolve(ASSETS_ROOT, 'office-addin/taskpane.html'), 'utf8'));

  for (const size of [16, 32, 64, 80]) {
    const icon = await handleAddinStatic(new Request(`http://127.0.0.1/addin/assets/icon-${size}.png`));
    assert.equal(icon.status, 200, `icon-${size}`);
    assert.equal(icon.headers.get('content-type'), 'image/png');
    const bytes = Buffer.from(await icon.arrayBuffer());
    assert.deepEqual(bytes, readFileSync(resolve(ASSETS_ROOT, `office-addin/assets/icon-${size}.png`)));
  }
});

await test('静态：WPS 侧脚本、ribbon、图标能取到且 content-type 正确', async () => {
  const expected = [
    ['/main.js', 'wps-addin/main.js', /javascript/],
    ['/connectorSuiteUi.js', 'wps-addin/connectorSuiteUi.js', /javascript/],
    ['/tableFormatPanel.js', 'wps-addin/tableFormatPanel.js', /javascript/],
    ['/ribbon.xml', 'wps-addin/ribbon.xml', /xml/],
    ['/icon.png', 'wps-addin/icon.png', /image\/png/],
    ['/images/agent.svg', 'wps-addin/images/agent.svg', /image\/svg\+xml/],
    ['/images/connector.svg', 'wps-addin/images/connector.svg', /image\/svg\+xml/],
    ['/images/js-debug.svg', 'wps-addin/images/js-debug.svg', /image\/svg\+xml/],
  ];
  for (const [urlPath, file, type] of expected) {
    const res = await handleAddinStatic(new Request(`http://127.0.0.1${urlPath}`));
    assert.equal(res.status, 200, urlPath);
    assert.match(res.headers.get('content-type'), type, urlPath);
    assert.deepEqual(Buffer.from(await res.arrayBuffer()), readFileSync(resolve(ASSETS_ROOT, file)), urlPath);
  }
});

await test('静态：表外路径、目录请求、穿越一律 404/403', async () => {
  const notFoundPaths = [
    '/shared/toolSchemas.js',              // 白名单外：不该把清单给浏览器
    '/shared/toolSchemas.js.bak-20261209-174600',
    '/office/manifest.xml',
    '/icon.svg',
    '/wps-addin/pane.html',                // 磁盘目录结构不是访问路径
    '/addin/../shared/toolSchemas.js',
    '/%2e%2e/package.json',
    '/shared/',                            // 目录请求不列目录
    '/addin/',
    '/nonexistent.js',
  ];
  for (const p of notFoundPaths) {
    const res = await handleAddinStatic(new Request(`http://127.0.0.1${p}`));
    assert.equal(res.status, 404, p);
    const data = await res.json();
    assert.equal(data.ok, false, p);
  }
  // resolveTarget 层面也要挡住穿越：编码后的 .. 解码后不在白名单里
  assert.equal(resolveTarget('/../../etc/passwd', new URLSearchParams()), null);
  assert.equal(resolveTarget('/shared/toolSchemas.js', new URLSearchParams()), null);
});

await test('静态：只允许 GET/HEAD，HEAD 不带 body，OPTIONS 走接口层', async () => {
  for (const method of ['POST', 'PUT', 'DELETE']) {
    const res = await handleAddinStatic(new Request('http://127.0.0.1/main.js', { method }));
    assert.equal(res.status, 405, method);
  }
  const head = await handleAddinStatic(new Request('http://127.0.0.1/main.js', { method: 'HEAD' }));
  assert.equal(head.status, 200);
  assert.equal(head.headers.get('content-length'), String(readFileSync(resolve(ASSETS_ROOT, 'wps-addin/main.js')).length));
  assert.equal((await head.arrayBuffer()).byteLength, 0);
});

await test('静态：/health 返回 JSON（manifest 引用它）', async () => {
  const res = await handleAddinStatic(new Request('http://127.0.0.1/health'));
  assert.equal(res.status, 200);
  const data = await res.json();
  assert.equal(data.ok, true);
  assert.equal(data.name, 'connector-suite-dsh');
});

await test('静态：接口层把非 /api 路径转给静态服务', async () => {
  const res = await handleConnectorFetch(new Request('http://127.0.0.1/addin/taskpane.js'), { origin: ORIGIN });
  assert.equal(res.status, 200);
  assert.match(res.headers.get('content-type'), /javascript/);
  // /api 下的路径不该被静态服务截走
  const api = await handleConnectorFetch(new Request('http://127.0.0.1/api/health'), { origin: ORIGIN });
  assert.equal(api.status, 200);
  assert.equal((await api.json()).name, 'connector-suite-dsh');
});

// ── 2. HTTPS 监听 ───────────────────────────────────────────────────────
await test('https：证书缺失时抛错而不是崩，调用方能降级', async () => {
  await assert.rejects(
    () => listenFixedPortHttps(40261, { certPath: '/nonexistent/localhost.pem', keyPath: '/nonexistent/localhost-key.pem' }),
    (error) => error instanceof Error,
  );
});

// ── 3. 握手标识 ─────────────────────────────────────────────────────────
await test('握手：register 返回 token，handshake 免 token', async () => {
  reset();
  // register 本身仍然要标识（只有 health / handshake 免标识），所以先握手拿一个。
  const handshake = await handleConnectorFetch(new Request('http://127.0.0.1/api/handshake'), { origin: ORIGIN });
  assert.equal(handshake.status, 200);
  const handshakeData = await handshake.json();

  const res = await register(handshakeData.token);
  assert.equal(typeof res.data.token, 'string');
  assert.equal(res.data.token.length, 48);
  assert.equal(res.data.token, handshakeData.token, 'register 返回的标识必须和握手给的是同一个');
  assert.equal(res.data.session.sessionId.length > 0, true);
});

await test('握手：authorization: Bearer 与 x-connector-token 等价', async () => {
  reset();
  const token = await handshakeToken();
  const viaHeader = await call('GET', '/api/sessions', { token });
  assert.equal(viaHeader.status, 200);
  const viaBearer = await call('GET', '/api/sessions', { headers: { authorization: `Bearer ${token}` } });
  assert.equal(viaBearer.status, 200);
  assert.equal(viaBearer.data.count, viaHeader.data.count);

  const wrong = await call('GET', '/api/sessions', { headers: { authorization: 'Bearer nope' } });
  assert.equal(wrong.status, 401);
  assert.equal(wrong.data.error.code, 'UNAUTHORIZED');
  const missing = await call('GET', '/api/sessions');
  assert.equal(missing.status, 401);
});

// ── 4. 补齐接口 ─────────────────────────────────────────────────────────
await test('接口：HTTP provider-binding 写入被拒，可信绑定与会话查询正常', async () => {
  reset();
  const token = await handshakeToken();
  const { session } = (await register(token)).data;
  const id = session.sessionId;

  const empty = await call('GET', `/api/agent/${id}/provider-binding?provider=deepseek`, { token });
  assert.equal(empty.status, 200);
  assert.equal(empty.data.binding, null);

  const saved = await call('POST', `/api/agent/${id}/provider-binding`, {
    token, body: { provider:'deepseek', binding:{threadId:'T-1'} },
  });
  assert.equal(saved.status,403);
  await bindDocument({threadId:'T-1',sessionId:id,identity,threadTitle:'评估对话'});
  const readBack = await call('GET', `/api/agent/${id}/provider-binding?provider=deepseek`, { token });
  assert.equal(readBack.data.binding.threadTitle,'评估对话');
  const rebind = await call('POST', `/api/agent/${id}/rebind`, { token, body: { provider: 'deepseek' } });
  assert.equal(rebind.status,403);
  await unbindDocument({threadId:'T-1',sessionId:id,identity});
  assert.equal((await call('GET', `/api/agent/${id}/provider-binding?provider=deepseek`, { token })).data.binding, null);

  const thread = await call('GET', `/api/sessions/${id}/binding/current-thread`, { token });
  assert.equal(thread.status, 200);
  assert.equal(thread.data.threadId, '');

  const context = await call('GET', `/api/sessions/${id}/context`, { token });
  assert.equal(context.status, 200);
  assert.equal(context.data.sessionId, id);
  assert.deepEqual(context.data.operationScope, { mode: 'document' });

  const status = await call('GET', `/api/agent/${id}/status`, { token });
  assert.equal(status.status, 200);
  assert.equal(status.data.run, null);

  const providers = await call('GET', '/api/agent/providers', { token });
  assert.equal(providers.status, 200);
  assert.ok(providers.data.providers.some((p) => p.id === 'deepseek'));

  const catalog = await call('GET', '/api/agent/catalog?provider=deepseek', { token });
  // Without the DSH host services, failure is explicit; Codex is not a fallback.
  assert.equal(catalog.status, 503);
  assert.equal(catalog.data.error.code, 'DEEPSEEK_CATALOG_UNAVAILABLE');

  const removed = await call('DELETE', `/api/sessions/${id}`, { token });
  assert.equal(removed.status, 200);
  assert.equal((await call('GET', `/api/sessions/${id}/context`, { token })).status, 404);
});

await test('接口：聊天类与操作类一律 501，带中文说明', async () => {
  reset();
  const token = await handshakeToken();
  const { session } = (await register(token)).data;
  const id = session.sessionId;
  const cases = [
    ['GET', `/api/agent/${id}/history`],
    ['POST', `/api/agent/${id}/message`],
    ['POST', `/api/agent/${id}/interrupt`],
    ['GET', '/api/operations/op-1'],
    ['POST', '/api/operations/op-1/cancel'],
  ];
  for (const [method, path] of cases) {
    const res = await call(method, path, { token, body: method === 'POST' ? {} : undefined });
    assert.equal(res.status, 501, `${method} ${path}`);
    assert.equal(res.data.ok, false, path);
    assert.equal(res.data.error.code, 'NOT_IMPLEMENTED', path);
    assert.match(res.data.error.message, /尚未实现/, path);
  }
});

await test('接口：项目与对话目录返回 200 + 空列表', async () => {
  const token = await handshakeToken();
  for (const [method, path] of [
    ['GET', '/api/projects'], ['POST', '/api/projects/reload'],
    ['GET', '/api/threads'], ['POST', '/api/threads/reload'],
  ]) {
    const res = await call(method, path, { token, body: method === 'POST' ? {} : undefined });
    assert.equal(res.status, 200, path);
    assert.equal(res.data.ok, true, path);
    const list = path.includes('projects') ? res.data.projects : res.data.threads;
    assert.deepEqual(list, [], path);
  }
});

await test('接口：已知和未知 Office 工具 HTTP 请求均拒绝', async () => {
  reset();
  const token = await handshakeToken();
  const { session } = (await register(token)).data;
  const id = session.sessionId;

  // 无可信对话身份的 HTTP 请求，无论工具是否存在，均在执行前拒绝。
  const known = await call('POST', '/api/tools/office/list_excel_word_data_sources', {
    token,
    body: { sessionId: id, address: 'A1:B2' },
  });
  assert.notEqual(known.status, 404, '已知 office 工具不该 404');
  assert.notEqual(known.data?.error?.code, 'TOOL_NOT_FOUND');

  const unknown = await call('POST', '/api/tools/office/no_such_office_tool', { token, body: { sessionId: id } });
  assert.equal(unknown.status, 403);
  assert.equal(unknown.data.error.code, 'TRUSTED_IDENTITY_REQUIRED');
  assert.equal(known.status, 403);
  assert.equal(known.data.error.code, 'TRUSTED_IDENTITY_REQUIRED');
});

// ── 5. 文档清单对齐（面板列表与实际打开的文件一致）─────────────────────
await test('reconcile：同一个客户端关掉文档后旧会话被清掉', async () => {
  reset();
  const token = await handshakeToken();
  // 打开着 255、256 和一张表
  const first = await call('POST', '/api/sessions/reconcile', {
    token,
    body: {
      clientId: 'wps-client-a',
      host: 'wpp',
      documents: [
        { sessionId: 'wps-wpp-255', documentName: '文字文稿(255).docx', documentKey: '/tmp/255.docx' },
        { sessionId: 'wps-wpp-256', documentName: '文字文稿(256).docx', documentKey: '/tmp/256.docx' },
      ],
    },
  });
  assert.equal(first.status, 200);
  assert.equal(first.data.count, 2);
  assert.deepEqual(first.data.removed, []);

  // 256 关掉了，再报一次：只剩 255，256 的会话要被删掉
  const second = await call('POST', '/api/sessions/reconcile', {
    token,
    body: {
      clientId: 'wps-client-a',
      host: 'wpp',
      documents: [{ sessionId: 'wps-wpp-255', documentName: '文字文稿(255).docx', documentKey: '/tmp/255.docx' }],
    },
  });
  assert.equal(second.data.count, 1);
  assert.deepEqual(second.data.removed, ['wps-wpp-256']);

  const listed = await call('GET', '/api/sessions', { token });
  const ids = listed.data.sessions.map((s) => s.sessionId);
  assert.ok(ids.includes('wps-wpp-255'), '还开着的文档必须在列表里');
  assert.ok(!ids.includes('wps-wpp-256'), '关掉的文档不能继续显示在线');
});

await test('reconcile：另一个客户端的会话不受影响', async () => {
  reset();
  const token = await handshakeToken();
  await call('POST', '/api/sessions/reconcile', {
    token,
    body: {
      clientId: 'wps-client-a',
      host: 'et',
      documents: [{ sessionId: 'wps-et-a1', documentName: 'A.xlsx', documentKey: '/tmp/a.xlsx' }],
    },
  });
  await call('POST', '/api/sessions/reconcile', {
    token,
    body: {
      clientId: 'wps-client-b',
      host: 'et',
      documents: [{ sessionId: 'wps-et-b1', documentName: 'B.xlsx', documentKey: '/tmp/b.xlsx' }],
    },
  });
  // A 只剩别的文档了，B 的会话不能被连带清掉
  const result = await call('POST', '/api/sessions/reconcile', {
    token,
    body: {
      clientId: 'wps-client-a',
      host: 'et',
      documents: [{ sessionId: 'wps-et-a2', documentName: 'A2.xlsx', documentKey: '/tmp/a2.xlsx' }],
    },
  });
  assert.deepEqual(result.data.removed, ['wps-et-a1']);
  const ids = (await call('GET', '/api/sessions', { token })).data.sessions.map((s) => s.sessionId);
  assert.ok(ids.includes('wps-et-b1'), '别的加载项进程报的会话必须留着');
});

await test('reconcile：文档另存成新文件后旧会话消失、新会话按未绑定出现', async () => {
  reset();
  const token = await handshakeToken();
  // 先按旧路径注册并绑到对话 T-1
  const old = (await register(token, { clientId: 'wps-client-a', documentKey: '/tmp/235.xlsx', documentName: '工作簿(235).xlsx' })).data.session;
  await bindDocument({threadId:'T-1',sessionId:old.sessionId,identity,threadTitle:'评估对话'});

  // 另存成新路径：这是另一个文件，绑定不该自动继承（否则会误绑到别的文件上），
  // 但旧会话必须从列表里消失，不能继续显示成"已绑定"。
  const result = await call('POST', '/api/sessions/reconcile', {
    token,
    body: {
      clientId: 'wps-client-a',
      host: 'et',
      documents: [{ sessionId: 'wps-et-new', documentName: '工作簿(236).xlsx', documentKey: '/tmp/236.xlsx' }],
    },
  });
  assert.equal(result.data.count, 1);
  assert.equal(result.data.sessions[0].documentName, '工作簿(236).xlsx');
  assert.equal(result.data.sessions[0].binding, null, '新文件是另一个文档，不能继承旧文件的绑定');

  const ids = (await call('GET', '/api/sessions', { token })).data.sessions.map((s) => s.sessionId);
  assert.ok(!ids.includes(old.sessionId), '旧文件的会话必须清掉');
});

// ── 汇总 ────────────────────────────────────────────────────────────────
const failed = results.filter((r) => !r.ok);
for (const r of results) {
  console.log(`${r.ok ? '✓' : '✗'} ${r.name}`);
  if (!r.ok) console.log(`   ${String(r.error?.stack || r.error).split('\n').slice(0, 6).join('\n   ')}`);
}
console.log(`\n${results.length - failed.length}/${results.length} 通过`);
rmSync(testRoot, { recursive: true, force: true });
if (failed.length) process.exitCode = 1;
