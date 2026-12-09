// 离线测试：不依赖 DSH、不占固定端口，直接调 handleConnectorFetch。
// 跑法：node test/offline.test.mjs
import { strict as assert } from 'node:assert';
import { mkdtemp } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

// 必须在 import 任何会话/绑定模块之前设好：绑定文件路径在模块顶层就求值了，
// 不设的话 /api/sessions/S1/binding 这类用例会写进本机真实的 runtime 目录。
const runtimeRoot = await mkdtemp(join(tmpdir(), 'cs-offline-'));
process.env.WPS_CONNECTOR_RUNTIME_ROOT = runtimeRoot;

const routes = await import('../routes.js');
const store = routes._store;

// 每个用例前把内存状态清干净，避免互相串
function reset() {
  store.sessions.clear();
  store.commands.clear();
  store.bindings = { bindings: [] };
  store.agentProviderState = { version: 1, threads: {} };
}

let passed = 0;
const failures = [];
async function test(name, fn) {
  reset();
  try { await fn(); passed += 1; console.log(`  ✓ ${name}`); }
  catch (error) { failures.push(name); console.log(`  ✗ ${name}\n    ${error?.message || error}`); }
}

const call = async (method, path, { body, token, origin } = {}) => {
  const headers = { 'content-type': 'application/json' };
  if (token) headers['x-connector-token'] = token;
  if (origin) headers['origin'] = origin;
  const request = new Request('http://127.0.0.1' + path, {
    method, headers, body: body === undefined ? undefined : JSON.stringify(body),
  });
  const response = await routes.handleConnectorFetch(request, { origin: 'http://127.0.0.1:61344' });
  return { status: response.status, data: JSON.parse(await response.text()) };
};

console.log('连通性');

await test('健康检查不需要标识', async () => {
  const res = await call('GET', '/api/connector/health');
  assert.equal(res.status, 200);
  assert.equal(res.data.ok, true);
  assert.equal(res.data.name, 'connector-suite-dsh');
});

await test('握手返回 48 位标识', async () => {
  const res = await call('GET', '/api/connector/handshake');
  assert.equal(res.status, 200);
  assert.equal(res.data.token.length, 48);
});

await test('不带标识访问受保护接口返回 401', async () => {
  const res = await call('GET', '/api/connector/sessions');
  assert.equal(res.status, 401);
  assert.equal(res.data.error.code, 'UNAUTHORIZED');
});

await test('错误标识返回 401', async () => {
  const res = await call('GET', '/api/connector/sessions', { token: 'x'.repeat(48) });
  assert.equal(res.status, 401);
});

await test('跨站请求直接拒绝', async () => {
  const request = new Request('http://127.0.0.1/api/connector/health', { headers: { 'sec-fetch-site': 'cross-site' } });
  const response = await routes.handleConnectorFetch(request, {});
  assert.equal(response.status, 403);
});

console.log('会话与绑定');

const token = (await call('GET', '/api/connector/handshake')).data.token;

await test('注册会话返回完整字段', async () => {
  const res = await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'et', documentName: '报表.xlsx', documentKey: '/tmp/a.xlsx' } });
  assert.equal(res.status, 200);
  assert.equal(res.data.session.sessionId, 'S1');
  assert.equal(res.data.session.host, 'et');
  assert.equal(res.data.session.status, 'online');
  assert.ok('commandPump' in res.data.session);
  assert.ok('commandQueueLength' in res.data.session);
});

await test('同宿主同文档重复注册只留一个会话', async () => {
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx' } });
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S2', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx' } });
  const list = await call('GET', '/api/connector/sessions?includeOffline=true', { token });
  assert.equal(list.data.count, 1);
  assert.equal(list.data.sessions[0].sessionId, 'S2');
});

await test('绑定保存后能查回', async () => {
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx' } });
  const saved = await call('POST', '/api/sessions/S1/binding', { token, body: { binding: { projectName: 'P', projectId: '/p' } } });
  assert.equal(saved.status, 200);
  assert.ok(saved.data.binding.bindingId);
  const read = await call('GET', '/api/sessions/S1/binding', { token });
  assert.equal(read.data.binding.projectName, 'P');
});

await test('绑定内容为空等于解除绑定', async () => {
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx' } });
  await call('POST', '/api/sessions/S1/binding', { token, body: { binding: { projectName: 'P', projectId: '/p' } } });
  const res = await call('POST', '/api/sessions/S1/binding', { token, body: { binding: {} } });
  assert.equal(res.status, 200);
  assert.equal(res.data.binding, null);
});

await test('只有对话号没有项目时也能绑定', async () => {
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx' } });
  const res = await call('POST', '/api/sessions/S1/binding', { token, body: { binding: { threadId: 'T1' } } });
  assert.equal(res.status, 200);
  assert.equal(res.data.binding.threadId, 'T1');
});

await test('解除绑定', async () => {
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx' } });
  await call('POST', '/api/sessions/S1/binding', { token, body: { binding: { projectName: 'P', projectId: '/p' } } });
  const res = await call('DELETE', '/api/sessions/S1/binding', { token });
  assert.equal(res.status, 200);
  assert.equal(res.data.binding, null);
});

await test('会话不存在返回 404', async () => {
  const res = await call('GET', '/api/sessions/NOPE/binding', { token });
  assert.equal(res.status, 404);
  assert.equal(res.data.error.code, 'SESSION_NOT_FOUND');
});

console.log('工具调用链路');

await test('完整链路：调用 → 取命令 → 回传 → 拿结果', async () => {
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx' } });
  await call('POST', '/api/sessions/S1/binding', { token, body: { binding: { projectName: 'P', projectId: '/p' } } });
  const pending = call('POST', '/api/connector/tools/et/read_range', { token, body: { projectId: '/p', address: 'A1:B2' } });
  await new Promise((resolve) => setTimeout(resolve, 20));
  const next = await call('GET', '/api/sessions/S1/commands/next', { token });
  assert.equal(next.data.command.toolName, 'et.read_range');
  assert.equal(next.data.command.input.address, 'A1:B2');
  await call('POST', `/api/commands/${next.data.command.commandId}/result`, { token, body: { ok: true, result: { values: [[1, 2]] } } });
  const done = await pending;
  assert.equal(done.status, 200);
  assert.deepEqual(done.data.values, [[1, 2]]);
});

await test('加载项回传失败时工具调用方收到错误', async () => {
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx' } });
  await call('POST', '/api/sessions/S1/binding', { token, body: { binding: { projectName: 'P', projectId: '/p' } } });
  const pending = call('POST', '/api/connector/tools/et/read_range', { token, body: { projectId: '/p', address: 'A1' } });
  await new Promise((resolve) => setTimeout(resolve, 20));
  const next = await call('GET', '/api/sessions/S1/commands/next', { token });
  await call('POST', `/api/commands/${next.data.command.commandId}/result`, { token, body: { ok: false, error: { code: 'RANGE_NOT_FOUND', message: '区域不存在' } } });
  const done = await pending;
  assert.equal(done.status, 404);
  assert.equal(done.data.error.code, 'RANGE_NOT_FOUND');
});

await test('有在途命令时再取返回 busy', async () => {
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx' } });
  await call('POST', '/api/sessions/S1/binding', { token, body: { binding: { projectName: 'P', projectId: '/p' } } });
  const pending = call('POST', '/api/connector/tools/et/read_range', { token, body: { projectId: '/p', address: 'A1' } });
  await new Promise((resolve) => setTimeout(resolve, 20));
  await call('GET', '/api/sessions/S1/commands/next', { token });
  const second = await call('GET', '/api/sessions/S1/commands/next', { token });
  assert.equal(second.data.busy, true);
  assert.equal(second.data.command, null);
  const first = await call('GET', '/api/connector/debug/commands', { token });
  const id = first.data.active[0].commandId;
  await call('POST', `/api/commands/${id}/result`, { token, body: { ok: true, result: {} } });
  await pending;
});

await test('没给绑定时工具调用被拒绝', async () => {
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx' } });
  const res = await call('POST', '/api/connector/tools/et/read_range', { token, body: { address: 'A1' } });
  assert.equal(res.status, 409);
  assert.equal(res.data.error.code, 'PROJECT_BINDING_REQUIRED');
});

await test('宿主不匹配时工具调用被拒绝', async () => {
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'wpp', documentName: 'a.docx', documentKey: '/tmp/a.docx' } });
  await call('POST', '/api/sessions/S1/binding', { token, body: { binding: { projectName: 'P', projectId: '/p' } } });
  const res = await call('POST', '/api/connector/tools/et/read_range', { token, body: { projectId: '/p', sessionId: 'S1', address: 'A1' } });
  assert.equal(res.status, 409);
  assert.equal(res.data.error.code, 'SESSION_HOST_MISMATCH');
});

await test('未知工具返回 404', async () => {
  const res = await call('POST', '/api/connector/tools/et/no_such_tool', { token, body: {} });
  assert.equal(res.status, 404);
  assert.equal(res.data.error.code, 'TOOL_NOT_FOUND');
});

console.log('辅助接口');

await test('工具清单返回 134 条', async () => {
  const res = await call('GET', '/api/connector/tools/schema', { token });
  assert.equal(res.status, 200);
  assert.equal(res.data.tools.length, 134);
});

await test('调试接口统计命令状态', async () => {
  const res = await call('GET', '/api/connector/debug/commands', { token });
  assert.equal(res.status, 200);
  assert.ok('total' in res.data);
  assert.ok('byStatus' in res.data);
});

await test('剪贴板拒绝非面板来源', async () => {
  const res = await call('GET', '/api/connector/clipboard', { token, origin: 'http://evil.example' });
  assert.equal(res.status, 403);
  assert.equal(res.data.error.code, 'AGENT_ORIGIN_REFUSED');
});

await test('会话列表回显筛选条件', async () => {
  const res = await call('GET', '/api/connector/sessions?onlyOnline=true', { token });
  assert.equal(res.data.filters.onlyOnline, true);
  assert.equal(res.data.filters.includeOffline, false);
});

console.log('call 转发');

await test('call 转发带会话号的路径', async () => {
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx' } });
  const res = await call('POST', '/api/connector/call', { token, body: { method: 'POST', path: '/api/sessions/S1/heartbeat', body: { clientVersion: '1.0' } } });
  assert.equal(res.status, 200);
  assert.equal(res.data.session.clientVersion, '1.0');
});

await test('call 转发带查询参数', async () => {
  const res = await call('POST', '/api/connector/call', { token, body: { method: 'GET', path: '/api/sessions', query: { onlyOnline: 'true' } } });
  assert.equal(res.data.filters.onlyOnline, true);
});

await test('call 拒绝非 /api 路径', async () => {
  const res = await call('POST', '/api/connector/call', { token, body: { method: 'POST', path: '/etc/passwd' } });
  assert.equal(res.status, 400);
  assert.equal(res.data.error.code, 'INVALID_ARGUMENT');
});

await test('call 拒绝自己调用自己', async () => {
  const res = await call('POST', '/api/connector/call', { token, body: { method: 'POST', path: '/api/call' } });
  assert.equal(res.status, 400);
});

await test('call 拒绝不支持的方法', async () => {
  const res = await call('POST', '/api/connector/call', { token, body: { method: 'PUT', path: '/api/sessions' } });
  assert.equal(res.status, 400);
});

await test('未知路径返回 404', async () => {
  const res = await call('GET', '/api/connector/nope', { token });
  assert.equal(res.status, 404);
  assert.equal(res.data.error.code, 'NOT_FOUND');
});

console.log('面板视图');

await test('未设置时默认连接器页签', async () => {
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx' } });
  const res = await call('GET', '/api/sessions/S1/pane-view', { token });
  assert.equal(res.status, 200);
  assert.equal(res.data.view, 'connector');
});

await test('写入并读回页签', async () => {
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx' } });
  await call('POST', '/api/sessions/S1/pane-view', { token, body: { view: 'agent' } });
  const res = await call('GET', '/api/sessions/S1/pane-view', { token });
  assert.equal(res.data.view, 'agent');
});

await test('中文别名归一成标准页签名', async () => {
  await call('POST', '/api/sessions/register', { token, body: { sessionId: 'S1', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx' } });
  const res = await call('POST', '/api/sessions/S1/pane-view', { token, body: { view: '格式模板' } });
  assert.equal(res.data.view, 'table-format');
  const bad = await call('POST', '/api/sessions/S1/pane-view', { token, body: { view: '乱写的' } });
  assert.equal(bad.data.view, 'connector');
});

await test('会话不存在时面板视图返回 404', async () => {
  const res = await call('GET', '/api/sessions/NOPE/pane-view', { token });
  assert.equal(res.status, 404);
});

console.log('');
console.log(failures.length ? `失败 ${failures.length} 项：${failures.join('、')}` : `全部通过（${passed} 项）`);
process.exit(failures.length ? 1 : 0);
