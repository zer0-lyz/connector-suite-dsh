// 子智能体被拒时的结构化错误形状：离线测试，不依赖 DSH、不占端口、不碰本机真实数据。
// 做法：registerBindTools / registerDocumentTools 登记到假的 tools registry，尽量走真实
// 工具的 execute；身份用假的 workspaceRegistry + sessionController 目录解析出来。
// 绑定和会话状态落盘的文件由 WPS_CONNECTOR_RUNTIME_ROOT 指到临时目录。
// 跑法：node --test test/subagent-error-shape.test.mjs
import { strict as assert } from 'node:assert';
import { test } from 'node:test';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

// 必须在 import 任何会话/绑定模块之前设好：绑定文件路径在模块顶层就求值了。
const runtimeRoot = await mkdtemp(join(tmpdir(), 'cs-subagent-error-'));
process.env.WPS_CONNECTOR_RUNTIME_ROOT = runtimeRoot;
process.env.WPS_CONNECTOR_BINDINGS_PATH = join(runtimeRoot, 'bindings.json');
process.env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH = join(runtimeRoot, 'agents.json');
// 让"登记的地址"这类断言稳定：两个默认地址指到不可能被占用的端口 1。
process.env.WPS_CONNECTOR_BRIDGE_URL = 'http://127.0.0.1:1';
process.env.OFFICE_CONNECTOR_BRIDGE_URL = 'https://localhost:1';

const bindingStore = await import('../bindingStore.js');
const bindTools = await import('../bindTools.js');
const documentTools = await import('../documentTools.js');
const routes = await import('../routes.js');
const sessionStore = await import('../sessionStore.js');
const toolRunner = await import('../toolRunner.js');

const store = routes._store;

const ROOT = 'root-thread';
const PROJECT = 'proj-1';

/**
 * 假的 tools registry + DSH ctx。
 * controllerItems 是 sessionController.list 返回的会话条目（origin / parentSessionId 决定血缘）；
 * workspaceRegistry 只把 ROOT 归属到 PROJECT，作为身份解析的落点。
 */
function makeCtx(controllerItems) {
  const entries = new Map();
  const tools = {
    get: (name) => entries.get(name),
    register(def) {
      if (entries.has(def.name)) throw new Error(`tool ${def.name} is already registered`);
      entries.set(def.name, def);
      return () => { if (entries.get(def.name) === def) entries.delete(def.name); };
    },
  };
  const ctx = {
    get: () => tools,
    workspaceRegistry: { list: () => [{ id: PROJECT, path: '/p', title: '项目', sessionIds: [ROOT] }] },
    sessionController: { list: async () => ({ items: controllerItems }) },
  };
  return { tools, ctx };
}

function reset() {
  store.sessions.clear();
  store.commands.clear();
  store.bindings = { bindings: [] };
  store.agentProviderState = { version: 1, threads: {} };
  store.documentLocks = new Map();
  store.writeAudit = [];
}

/** 往会话库里塞一个在线 WPS 表格文档并绑到根对话。 */
function addBoundDocument(sessionId = 'doc-1') {
  const session = sessionStore.registerSession(store, {
    sessionId, host: 'et', documentName: `${sessionId}.xlsx`, documentKey: `/tmp/${sessionId}`, commandProtocol: 'execution-id-v1',
  });
  bindingStore.saveAgentThread(store, session, 'deepseek', { threadId: ROOT, projectId: PROJECT });
  return session;
}

test.after(async () => {
  await rm(runtimeRoot, { recursive: true, force: true });
});

test('子会话 bind 返回结构化对象而不是抛错', async () => {
  reset();
  const child = { sessionId: 'child-a', origin: 'subagent', parentSessionId: ROOT };
  const { tools, ctx } = makeCtx([child, { sessionId: ROOT }]);
  bindTools.registerBindTools(ctx);
  const def = tools.get('connector_suite_bind_document');
  assert.ok(def, 'bind_document 应已登记');
  const exec = { agent: { session: { id: 'child-a', header: { origin: 'subagent', parentSession: ROOT } } } };
  const result = await def.execute({ sessionId: 'doc-1' }, exec, {});
  assert.equal(typeof result, 'object', '返回对象而不是抛 Error');
  assert.equal(result.ok, false);
  assert.equal(result.code, 'SUBAGENT_BIND_NOT_ALLOWED');
  assert.equal(result.retryable, false);
  assert.equal(result.actingThreadId, 'child-a');
  assert.equal(result.rootThreadId, ROOT);
  assert.equal(result.delegationDepth, 1);
});

test('子会话 reconcile 返回结构化对象', async () => {
  reset();
  const child = { sessionId: 'child-a', origin: 'subagent', parentSessionId: ROOT };
  const { tools, ctx } = makeCtx([child, { sessionId: ROOT }]);
  bindTools.registerBindTools(ctx);
  const def = tools.get('connector_suite_reconcile_command');
  assert.ok(def, 'reconcile_command 应已登记');
  const exec = { agent: { session: { id: 'child-a', header: { origin: 'subagent', parentSession: ROOT } } } };
  const result = await def.execute({ commandId: 'c-1', decision: 'abandon', confirmed: true, confirmedStopped: true, reason: 'x' }, exec, {});
  assert.equal(result.ok, false);
  assert.equal(result.code, 'SUBAGENT_RECONCILE_NOT_ALLOWED');
  assert.equal(result.retryable, false);
  assert.equal(result.actingThreadId, 'child-a');
  assert.equal(result.rootThreadId, ROOT);
});

test('孤儿子会话（父会话不存在）返回 SUBAGENT_ROOT_THREAD_NOT_FOUND', async () => {
  reset();
  // parentSessionId 指向目录里不存在的会话：解析根身份时走 THREAD_NOT_FOUND → 包装成结构化。
  const child = { sessionId: 'child-a', origin: 'subagent', parentSessionId: 'ghost' };
  const { tools, ctx } = makeCtx([child, { sessionId: ROOT }]);
  bindTools.registerBindTools(ctx);
  const def = tools.get('connector_suite_bind_document');
  const exec = { agent: { session: { id: 'child-a', header: { origin: 'subagent', parentSession: 'ghost' } } } };
  const result = await def.execute({ sessionId: 'doc-1' }, exec, {});
  assert.equal(result.ok, false);
  assert.equal(result.code, 'SUBAGENT_ROOT_THREAD_NOT_FOUND');
  assert.equal(result.retryable, false);
  // 身份没解析出来，三个字段来自错误 details。
  assert.equal(result.actingThreadId, 'child-a');
  assert.equal(result.rootThreadId, 'ghost');
  assert.equal(result.delegationDepth, 1);
});

test('血缘成环的孤儿子会话同样返回 SUBAGENT_ROOT_THREAD_NOT_FOUND', async () => {
  reset();
  const childA = { sessionId: 'child-a', origin: 'subagent', parentSessionId: 'child-b' };
  const childB = { sessionId: 'child-b', origin: 'subagent', parentSessionId: 'child-a' };
  const { tools, ctx } = makeCtx([childA, childB]);
  bindTools.registerBindTools(ctx);
  const def = tools.get('connector_suite_bind_document');
  const exec = { agent: { session: { id: 'child-a', header: { origin: 'subagent', parentSession: 'child-b' } } } };
  const result = await def.execute({ sessionId: 'doc-1' }, exec, {});
  assert.equal(result.ok, false);
  assert.equal(result.code, 'SUBAGENT_ROOT_THREAD_NOT_FOUND');
  assert.equal(result.actingThreadId, 'child-a');
});

test('锁冲突的写工具返回 DOCUMENT_BUSY，retryable=true 且 holder 四字段齐全', async () => {
  reset();
  const session = addBoundDocument();
  // 另一个对话先持锁。
  bindingStore.acquireDocumentLock(store, session, {
    actingThreadId: 'holder-a', rootThreadId: 'holder-root', delegationDepth: 2,
  });
  const { tools, ctx } = makeCtx([{ sessionId: ROOT }]);
  // runner 走真实派发：acquireDocumentLock 在 dispatchToAgentSession 里抛 DOCUMENT_BUSY。
  await documentTools.registerDocumentTools(ctx, {}, {
    runner: (toolName, input, { identity }) => toolRunner.dispatchToAgentSession(store, toolName, input, identity),
  });
  const def = tools.get('connector_suite_et_write_range');
  assert.ok(def, 'et_write_range 应已登记');
  const exec = { agent: { session: { id: ROOT } } };
  const result = await def.execute({ sheetName: 'S', address: 'A1', values: [['1']] }, exec, {});
  assert.equal(result.ok, false);
  assert.equal(result.code, 'DOCUMENT_BUSY');
  assert.equal(result.retryable, true);
  assert.ok(result.holder, '应带 holder');
  assert.equal(result.holder.actingThreadId, 'holder-a');
  assert.equal(result.holder.rootThreadId, 'holder-root');
  assert.equal(result.holder.delegationDepth, 2);
  assert.ok(!Number.isNaN(Date.parse(result.holder.expiresAt)), 'holder.expiresAt 应是可解析的时间戳（锁记录里是 ISO 字符串）');
});

test('宿主两参调用（不传 call）时包装器仍返回结构化对象', async () => {
  // DSH 宿主只按 tool.execute(exec.arguments, exec) 两参调用（dsh-tools shared-C64KO75P.js:1535），
  // 第三参 call 永远不传——包装器的 `call = {}` 默认值是唯一防线，这里按真实形态验证。
  reset();
  const child = { sessionId: 'child-b', origin: 'subagent', parentSessionId: ROOT };
  const { tools, ctx } = makeCtx([child, { sessionId: ROOT }]);
  bindTools.registerBindTools(ctx);
  const def = tools.get('connector_suite_unbind_document');
  assert.ok(def, 'unbind_document 应已登记');
  const exec = { agent: { session: { id: 'child-b', header: { origin: 'subagent', parentSession: ROOT } } } };
  const result = await def.execute({ sessionId: 'doc-1' }, exec);
  assert.equal(result.ok, false);
  assert.equal(result.code, 'SUBAGENT_BIND_NOT_ALLOWED');
  assert.equal(result.retryable, false);
  assert.equal(result.actingThreadId, 'child-b');
  assert.equal(result.rootThreadId, ROOT);
});

test('锁记录缺 rootThreadId 时 holder 不拿调用者身份顶包', async () => {
  reset();
  const session = addBoundDocument();
  // 持有者记录异常地缺 rootThreadId（老数据/手工构造）。
  bindingStore.acquireDocumentLock(store, session, {
    actingThreadId: 'holder-bare', delegationDepth: 1,
  });
  const { tools, ctx } = makeCtx([{ sessionId: ROOT }]);
  await documentTools.registerDocumentTools(ctx, {}, {
    runner: (toolName, input, { identity }) => toolRunner.dispatchToAgentSession(store, toolName, input, identity),
  });
  const def = tools.get('connector_suite_et_write_range');
  const exec = { agent: { session: { id: ROOT } } };
  const result = await def.execute({ sheetName: 'S', address: 'A1', values: [['1']] }, exec, {});
  assert.equal(result.code, 'DOCUMENT_BUSY');
  assert.equal(result.holder.actingThreadId, 'holder-bare');
  // 持有者的 rootThreadId 缺失就留空，不能回落成调用者（ROOT）的根对话号。
  assert.equal(result.holder.rootThreadId, '');
});

test('非四个码的错误保持原来的抛错行为', async () => {
  reset();
  const { tools, ctx } = makeCtx([{ sessionId: ROOT }]);
  const runner = async () => { throw { code: 'INVALID_ARGUMENT', message: '工具参数必须是对象。' }; };
  await documentTools.registerDocumentTools(ctx, {}, { runner });
  const def = tools.get('connector_suite_et_read_range');
  const exec = { agent: { session: { id: ROOT } } };
  await assert.rejects(def.execute({ sheetName: 'S', address: 'A1' }, exec, {}), (error) => {
    assert.equal(error.message, '工具参数必须是对象。');
    return true;
  });
});
