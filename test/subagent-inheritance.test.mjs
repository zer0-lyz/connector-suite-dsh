// 子智能体继承父对话的文档绑定：离线测试，不依赖 DSH、不占端口、不碰本机真实数据。
// 做法：把根对话绑到一个文档，再构造"子智能体身份"（根对话身份 + actingThreadId）直接调派发和绑定模块。
// 绑定和会话状态落盘的文件由 WPS_CONNECTOR_RUNTIME_ROOT 指到临时目录。
// 跑法：node --test test/subagent-inheritance.test.mjs
import { strict as assert } from 'node:assert';
import { test } from 'node:test';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

// 必须在 import 任何会话/绑定模块之前设好：绑定文件路径在模块顶层就求值了。
const runtimeRoot = await mkdtemp(join(tmpdir(), 'cs-subagent-'));
process.env.WPS_CONNECTOR_RUNTIME_ROOT = runtimeRoot;
process.env.WPS_CONNECTOR_BINDINGS_PATH = join(runtimeRoot, 'bindings.json');
process.env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH = join(runtimeRoot, 'agents.json');
// 让"登记的地址"这类断言稳定：两个默认地址指到不可能被占用的端口 1。
process.env.WPS_CONNECTOR_BRIDGE_URL = 'http://127.0.0.1:1';
process.env.OFFICE_CONNECTOR_BRIDGE_URL = 'https://localhost:1';

const bindingStore = await import('../bindingStore.js');
const bind = await import('../bindTools.js');
const routes = await import('../routes.js');
const sessionStore = await import('../sessionStore.js');
const toolRunner = await import('../toolRunner.js');

const store = routes._store;

const ROOT = 'root-thread';
const PROJECT = 'proj-1';
const DOC = 'doc-1';

/** 根对话的身份：resolveThreadIdentity 对根对话返回的就是这个形状。 */
const rootIdentity = { threadId: ROOT, threadTitle: '主对话', projectId: PROJECT, projectPath: '/synthetic', projectName: '项目' };

/** 子智能体的身份：resolveThreadIdentity 对 origin='subagent' 的会话返回的形状。 */
function childIdentity(childId, depth = 1) {
  return {
    ...rootIdentity,
    actingThreadId: childId,
    rootThreadId: ROOT,
    parentSessionId: depth === 1 ? ROOT : 'child-a',
    delegationDepth: depth,
    inherited: true,
  };
}

function reset() {
  store.sessions.clear();
  store.commands.clear();
  store.bindings = { bindings: [] };
  store.agentProviderState = { version: 1, threads: {} };
  store.documentLocks = new Map();
  store.writeAudit = [];
}

/** 往会话库里塞一个在线 WPS 文字文档并绑到根对话。 */
function addBoundDocument(sessionId = DOC) {
  const session = sessionStore.registerSession(store, {
    sessionId, host: 'wpp', documentName: `${sessionId}.docx`, documentKey: `/tmp/${sessionId}`, commandProtocol: 'execution-id-v1',
  });
  bindingStore.saveAgentThread(store, session, 'deepseek', { threadId: ROOT, projectId: PROJECT });
  return session;
}

/** 模拟加载项回执：绑定校验要求会话号、文档键、执行号、工具名齐全。 */
function receiptOf(command, session) {
  return {
    sessionId: session.sessionId, documentKey: session.documentKey,
    executionId: command.executionId, toolName: command.toolName,
    ok: true, result: { ok: true },
  };
}

test.after(async () => {
  await rm(runtimeRoot, { recursive: true, force: true });
});

test('子智能体身份的占用状态是本对话，根对话之外的会话仍然是别的对话', () => {
  reset();
  const session = addBoundDocument();
  const child = childIdentity('child-a');
  assert.equal(bindingStore.deepseekBindingStatus(store, session, child), 'this-thread');
  assert.equal(bindingStore.deepseekBindingStatus(store, session, rootIdentity), 'this-thread');
  assert.equal(bindingStore.deepseekBindingStatus(store, session, { threadId: 'stranger', projectId: PROJECT }), 'other-thread');
});

test('子智能体不重新绑定就能派发写命令，命令可见且带发起人', async () => {
  reset();
  const session = addBoundDocument();
  const pending = toolRunner.dispatchToAgentSession(store, 'wpp.write_table_cell', { tableIndex: 0, row: 1, text: 'ok' }, childIdentity('child-a', 2));
  const taken = sessionStore.takeNextCommand(store, session);
  const command = taken.command && store.commands.get(taken.command.commandId);
  assert.ok(command, '命令应送达文档');
  assert.equal(command.toolName, 'wpp.write_table_cell');
  assert.equal(command.authScope, `agent:${ROOT}`);
  assert.equal(command.actor.actingThreadId, 'child-a');
  sessionStore.completeCommand(store, command, receiptOf(command, session));
  const result = await pending;
  assert.equal(result.ok, true);

  const visible = toolRunner.agentCommands(store, childIdentity('child-a'));
  assert.equal(visible.length, 1);
  assert.equal(visible[0].commandId, command.commandId);
  assert.deepEqual(visible[0].actor, {
    actingThreadId: 'child-a', rootThreadId: ROOT, delegationDepth: 2, inherited: true,
  });
  const audit = (store.writeAudit || []).at(-1);
  assert.equal(audit.actingThreadId, 'child-a');
  assert.equal(audit.rootThreadId, ROOT);
  assert.equal(audit.delegationDepth, 2);
  assert.equal(audit.commandId, command.commandId);
});

test('读命令不加文档写锁', async () => {
  reset();
  const session = addBoundDocument();
  const pending = toolRunner.dispatchToAgentSession(store, 'wpp.read_table', { tableIndex: 0 }, childIdentity('child-a'));
  assert.equal(bindingStore.readDocumentLock(store, session), null, '读命令不应持有写锁');
  const taken = sessionStore.takeNextCommand(store, session);
  const command = taken.command && store.commands.get(taken.command.commandId);
  sessionStore.completeCommand(store, command, receiptOf(command, session));
  await pending;
});

test('同一文档并发写：第二个子智能体拿到 DOCUMENT_BUSY，带持有者信息，命令不下发', async () => {
  reset();
  const session = addBoundDocument();
  const first = toolRunner.dispatchToAgentSession(store, 'wpp.write_table_cell', { tableIndex: 0, row: 1, text: 'A' }, childIdentity('child-a'));
  await new Promise((resolve) => setImmediate(resolve));

  await assert.rejects(
    () => toolRunner.dispatchToAgentSession(store, 'wpp.write_table_cell', { tableIndex: 0, row: 2, text: 'B' }, childIdentity('child-b')),
    (error) => {
      assert.equal(error.code, 'DOCUMENT_BUSY');
      assert.equal(error.status, 409);
      assert.equal(error.details.holderThreadId, 'child-a');
      assert.equal(error.details.rootThreadId, ROOT);
      assert.match(error.message, /child-a/);
      return true;
    },
  );
  assert.equal(store.commands.size, 1, '被拒的写不应入队');

  const taken = sessionStore.takeNextCommand(store, session);
  const command = taken.command && store.commands.get(taken.command.commandId);
  assert.equal(command.input.text, 'A');
  sessionStore.completeCommand(store, command, receiptOf(command, session));
  await first;

  assert.equal(bindingStore.readDocumentLock(store, session), null, '命令结束后应释放写锁');
  const second = toolRunner.dispatchToAgentSession(store, 'wpp.write_table_cell', { tableIndex: 0, row: 2, text: 'B' }, childIdentity('child-b'));
  const next = store.commands.get(sessionStore.takeNextCommand(store, session).command.commandId);
  assert.equal(next.input.text, 'B', '持有者完成后，等待的子智能体可以写');
  sessionStore.completeCommand(store, next, receiptOf(next, session));
  await second;
});

test('结果未知的写命令保留写锁，到期后自动失效', async () => {
  reset();
  const session = addBoundDocument();
  const originalTtl = process.env.WPS_CONNECTOR_DOCUMENT_LOCK_TTL_MS;
  process.env.WPS_CONNECTOR_DOCUMENT_LOCK_TTL_MS = '1';
  try {
    const lock = bindingStore.acquireDocumentLock(store, session, { actingThreadId: 'child-a', rootThreadId: ROOT, delegationDepth: 1 });
    assert.ok(lock.expiresAt <= Date.now() + 1);
    await new Promise((resolve) => setTimeout(resolve, 5));
    assert.equal(bindingStore.readDocumentLock(store, session), null);
  } finally {
    if (originalTtl === undefined) delete process.env.WPS_CONNECTOR_DOCUMENT_LOCK_TTL_MS;
    else process.env.WPS_CONNECTOR_DOCUMENT_LOCK_TTL_MS = originalTtl;
  }
});

test('同一子智能体连续写同一个文档不互斥', async () => {
  reset();
  const session = addBoundDocument();
  const first = toolRunner.dispatchToAgentSession(store, 'wpp.write_table_cell', { tableIndex: 0, row: 1, text: 'A' }, childIdentity('child-a'));
  const second = toolRunner.dispatchToAgentSession(store, 'wpp.write_table_cell', { tableIndex: 0, row: 2, text: 'B' }, childIdentity('child-a'));
  let settled = 0;
  second.then(() => { settled += 1; }, () => { settled += 1; });
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(settled, 0, '同一持有者的第二次写不应被 DOCUMENT_BUSY 拒绝');
  const c1 = store.commands.get(sessionStore.takeNextCommand(store, session).command.commandId);
  sessionStore.completeCommand(store, c1, receiptOf(c1, session));
  await first;
  const c2 = store.commands.get(sessionStore.takeNextCommand(store, session).command.commandId);
  assert.equal(c2.input.text, 'B');
  sessionStore.completeCommand(store, c2, receiptOf(c2, session));
  await second;
});

test('对账命令对子智能体不可见，直接调用被拒绝', async () => {
  reset();
  const session = addBoundDocument();
  const pending = toolRunner.dispatchToAgentSession(store, 'wpp.write_table_cell', { tableIndex: 0, row: 1, text: 'A' }, childIdentity('child-a'));
  const taken = sessionStore.takeNextCommand(store, session);
  const command = taken.command && store.commands.get(taken.command.commandId);
  sessionStore.completeCommand(store, command, receiptOf(command, session));
  await pending;

  await assert.rejects(
    async () => toolRunner.reconcileAgentCommand(store, childIdentity('child-a'), { commandId: command.commandId, decision: 'abandon' }),
    (error) => {
      assert.equal(error.code, 'SUBAGENT_RECONCILE_NOT_ALLOWED');
      assert.equal(error.status, 403);
      return true;
    },
  );
  assert.equal(toolRunner.agentCommands(store, childIdentity('child-a')).length, 1, '普通命令对子智能体仍可见');
});

test('子智能体调用绑定和解绑得到明确拒绝（不是 409 占用），绑定不被改动', async () => {
  reset();
  addBoundDocument();
  // 走真实的绑定入口，和主对话里的实际流程一致。
  await bind.bindDocument({ identity: rootIdentity, threadId: ROOT, sessionId: DOC });
  await assert.rejects(
    async () => bind.bindDocument({ identity: childIdentity('child-a'), threadId: ROOT, sessionId: DOC }),
    (error) => {
      assert.equal(error.code, 'SUBAGENT_BIND_NOT_ALLOWED');
      assert.equal(error.status, 403);
      assert.match(error.message, /继承/);
      assert.equal(error.details.actingThreadId, 'child-a');
      return true;
    },
  );
  await assert.rejects(
    async () => bind.unbindDocument({ identity: childIdentity('child-a'), threadId: ROOT, sessionId: DOC }),
    (error) => error.code === 'SUBAGENT_BIND_NOT_ALLOWED',
  );
  const session = store.sessions.get(DOC);
  assert.equal(bindingStore.deepseekBindingStatus(store, session, rootIdentity), 'this-thread', '绑定不应被改动');
  // 根对话自己仍然可以解绑。
  const result = await bind.unbindDocument({ identity: rootIdentity, threadId: ROOT, sessionId: DOC });
  assert.equal(result.ok, true);
  assert.equal(bindingStore.deepseekBindingStatus(store, session, rootIdentity), 'unbound');
});
