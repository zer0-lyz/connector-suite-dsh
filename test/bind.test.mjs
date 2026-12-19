// 对话侧绑定的离线测试：不依赖 DSH、不占端口、不碰本机真实数据。
// 做法：直接往插件自己的会话库里塞会话（registerSession），再调绑定模块。
// 绑定和会话状态落盘的文件由 WPS_CONNECTOR_RUNTIME_ROOT 指到临时目录。
// 跑法：node test/bind.test.mjs
import { strict as assert } from 'node:assert';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

// 必须在 import 任何会话/绑定模块之前设好：绑定文件路径在模块顶层就求值了。
const runtimeRoot = await mkdtemp(join(tmpdir(), 'cs-bind-'));
process.env.WPS_CONNECTOR_RUNTIME_ROOT = runtimeRoot;
process.env.WPS_CONNECTOR_BINDINGS_PATH = join(runtimeRoot, 'bindings.json');
process.env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH = join(runtimeRoot, 'agents.json');

const bindingStore = await import('../bindingStore.js');
const bind = await import('../bindTools.js');
const legacy = await import('../legacyBridge.js');
const routes = await import('../routes.js');
const sessionStore = await import('../sessionStore.js');

const store = routes._store;

// 再要一份指向"肯定没人听"的端口的实例。
// 插件自己的 40260/40261 在开发机上常常就是开着的，拿默认端口测断言会时绿时红，
// 所以把两个默认地址指到不可能被占用的端口 1，让"登记的地址"这类断言稳定。
process.env.WPS_CONNECTOR_BRIDGE_URL = 'http://127.0.0.1:1';
process.env.OFFICE_CONNECTOR_BRIDGE_URL = 'https://localhost:1';

function reset() {
  store.sessions.clear();
  store.commands.clear();
  store.bindings = { bindings: [] };
  store.agentProviderState = { version: 1, threads: {} };
}

/**
 * 往会话库里塞一个在线文档。
 * host 先过一遍 normalizeHost：加载项上报的 'Excel'/'Word' 会归一成 et/wpp，
 * 这里按插件真实行为走，免得测试断言建立在不会发生的输入上。
 */
function addSession(sessionId, host, documentName, { stale = false } = {}) {
  const session = sessionStore.registerSession(store, {
    sessionId, host, documentName, documentKey: `/tmp/${sessionId}`, commandProtocol: 'execution-id-v1',
  });
  if (stale) session.lastSeenAt = new Date(Date.now() - 120000).toISOString();
  return session;
}

/** 文档工具链路：绑定后调 runTool，再模拟加载项取命令、回传结果。 */
async function callViaRunTool(toolName, input) {
  const pending = routes.runTool(toolName, input, { identity: identity(T1) });
  await new Promise((resolve) => setTimeout(resolve, 20));
  const [session] = [...store.sessions.values()];
  const next = sessionStore.takeNextCommand(store, session);
  const command = store.commands.get(next.command.commandId);
  sessionStore.completeCommand(store, command, {
    sessionId: session.sessionId, documentKey: next.command.input.__wpsConnectorTarget.documentKey,
    executionId: next.command.executionId, toolName: next.command.toolName,
    ok: true,
    result: { ok: true, echo: { tool: next.command.toolName, input: next.command.input } },
  });
  return pending;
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
const identity = threadId => ({threadId, projectId:'P', projectPath:'/synthetic', projectName:'P'});

console.log('列出文档');

await test('没有打开的文档时返回空列表', async () => {
  const res = await bind.listDocuments({ identity: identity(T1), threadId: T1 });
  assert.equal(res.ok, true);
  assert.equal(res.count, 0);
  assert.deepEqual(res.documents, []);
});

await test('列出两个文档并带中文主机名', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  addSession('S2', 'wpp', '合同.docx');
  const res = await bind.listDocuments({ identity: identity(T1), threadId: T1 });
  assert.equal(res.count, 2);
  const labels = res.documents.map((d) => d.hostLabel).sort();
  assert.deepEqual(labels, ['WPS 文字', 'WPS 表格']);
  assert.equal(res.documents.every((d) => d.boundToThisThread === false), true);
});

await test('心跳过期的会话不算在线', async () => {
  addSession('S1', 'et', '预算表.xlsx', { stale: true });
  addSession('S2', 'et', '在用.xlsx');
  const res = await bind.listDocuments({ identity: identity(T1), threadId: T1 });
  assert.equal(res.count, 1);
  assert.equal(res.documents[0].sessionId, 'S2');
});

await test('已绑定的文档标出 boundToThisThread', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  const res = await bind.listDocuments({ identity: identity(T1), threadId: T1 });
  assert.equal(res.documents[0].boundToThisThread, true);
});

await test('别的对话绑定的文档不算本对话的', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ identity: identity(T2), threadId: T2, sessionId: 'S1' });
  const res = await bind.listDocuments({ identity: identity(T1), threadId: T1 });
  assert.equal(res.documents[0].boundToThisThread, false);
});

await test('旧绑定诊断只读且不暴露其他对话信息', async () => {
  const session = addSession('S1', 'et', '预算表.xlsx');
  const key = bindingStore.agentStateKey(session, 'deepseek');
  for (const raw of [
    { sessionId: 'old-session', host: 'et', documentKey: '/tmp/S1', threadId: 'secret-thread', projectId: 'secret-project', threadTitle: 'secret-title' },
    { sessionId: 'S1', host: 'et', documentKey: '/tmp/S1', threadId: 'secret-thread', threadTitle: 'secret-title' },
  ]) {
    store.agentProviderState.threads[key] = raw;
    const before = JSON.stringify({ bindings: store.bindings, threads: store.agentProviderState, binding: session.binding });
    const result = await bind.listDocuments({ identity: identity(T1), threadId: T1 });
    assert.equal(result.documents[0].ownership, 'legacy');
    assert.equal(result.documents[0].bindingDiagnostic.code, 'LEGACY_BINDING_BLOCKED');
    assert.match(result.documents[0].bindingDiagnostic.hint, /备份/);
    assert.doesNotMatch(JSON.stringify(result), /secret-thread|secret-project|secret-title|old-session/);
    await assert.rejects(() => bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' }), e => e.code === 'DOCUMENT_BINDING_OCCUPIED' && e.details.occupancy === 'legacy');
    assert.equal(JSON.stringify({ bindings: store.bindings, threads: store.agentProviderState, binding: session.binding }), before);
  }
  const untrusted = await bind.listDocuments({ threadId: T1 });
  assert.equal(untrusted.documents[0].bindingDiagnostic, undefined);
});

await test('面板明确选择接管时，旧绑定可以用当前对话重新绑定', async () => {
  const session = addSession('S2', 'et', '工作簿(238).xlsx');
  const key = bindingStore.agentStateKey(session, 'deepseek');
  store.agentProviderState.threads[key] = { sessionId: 'S2', host: 'et', documentKey: '/tmp/S2', threadId: 'secret-thread', threadTitle: 'secret-title' };
  const legacyKey = `deepseek::${sessionStore.canonicalDocumentKey(sessionStore.documentKeyFor(session))}`;
  store.agentProviderState.threads[legacyKey] = { threadId: 'secret-thread' };
  // 不点接管仍然拒绝。
  await assert.rejects(() => bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S2' }), e => e.code === 'DOCUMENT_BINDING_OCCUPIED');
  const result = await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S2', takeOver: true });
  assert.equal(result.ok, true);
  const saved = bindingStore.savedAgentThread(store, session, 'deepseek');
  assert.equal(saved.threadId, T1);
  assert.equal(saved.projectId, 'P');
  assert.equal(bindingStore.deepseekBindingStatus(store, session, identity(T1)), 'this-thread');
  // 旧键一并清掉，不留隐患。
  assert.equal(store.agentProviderState.threads[legacyKey], undefined);
  assert.doesNotMatch(JSON.stringify(saved), /secret-thread|secret-title/);
});

await test('解绑时一并清掉旧规则留下的记录', async () => {
  const session = addSession('S3', 'et', '旧表.xlsx');
  const legacyKey = `deepseek::${sessionStore.canonicalDocumentKey(sessionStore.documentKeyFor(session))}`;
  store.agentProviderState.threads[legacyKey] = { threadId: 'secret-thread' };
  assert.equal(bindingStore.deepseekBindingStatus(store, session, identity(T1)), 'legacy');
  await bind.unbindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S3', releaseOccupied: true });
  assert.equal(store.agentProviderState.threads[legacyKey], undefined);
  assert.equal(bindingStore.deepseekBindingStatus(store, session, identity(T1)), 'unbound');
});

await test('旧项目绑定也诊断，正常状态不出现旧绑定提示', async () => {
  const session = addSession('S1', 'et', '预算表.xlsx');
  store.bindings.bindings.push({ documentKey: session.documentKey, threadId: 'hidden-owner' });
  let result = await bind.listDocuments({ identity: identity(T1), threadId: T1 });
  assert.equal(result.documents[0].bindingDiagnostic.code, 'LEGACY_BINDING_BLOCKED');
  assert.doesNotMatch(JSON.stringify(result), /hidden-owner/);
  store.bindings.bindings = [];
  const legacyKey = `deepseek::${sessionStore.canonicalDocumentKey(sessionStore.documentKeyFor(session))}`;
  store.agentProviderState.threads[legacyKey] = { threadId: 'hidden-legacy-owner' };
  result = await bind.listDocuments({ identity: identity(T1), threadId: T1 });
  assert.equal(result.documents[0].bindingDiagnostic.code, 'LEGACY_BINDING_BLOCKED');
  assert.doesNotMatch(JSON.stringify(result), /hidden-legacy-owner/);
  delete store.agentProviderState.threads[legacyKey];
  result = await bind.listDocuments({ identity: identity(T1), threadId: T1 });
  assert.equal(result.documents[0].ownership, 'unbound');
  assert.equal(result.documents[0].bindingDiagnostic, undefined);
});

console.log('绑定');

await test('只有一个文档开着时可以省略会话号', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  const res = await bind.bindDocument({ identity: identity(T1), threadId: T1 });
  assert.equal(res.ok, true);
  assert.equal(res.sessionId, 'S1');
  assert.equal(res.hostLabel, 'WPS 表格');
  assert.ok(res.boundAt, '要记下绑定时间');
});

await test('绑定写进插件自己的会话库而不是发 HTTP', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1', threadTitle: '预算复核' });
  const session = store.sessions.get('S1');
  assert.equal(session.binding.threadId, T1);
  assert.equal(session.binding.threadTitle, '预算复核');
  // 对话绑定也要落一份，否则文档工具按 threadId 找不到它。
  assert.equal(routes.savedAgentThread(store, session, 'deepseek').threadId, T1);
});

await test('没有文档开着时拒绝并说明该怎么做', async () => {
  await assert.rejects(() => bind.bindDocument({ identity: identity(T1), threadId: T1 }), (error) => {
    assert.equal(error.code, 'NO_DOCUMENT_OPEN');
    assert.match(error.message, /先打开一个表格或文档/);
    return true;
  });
});

await test('多个文档开着且没指定时要求指定', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  addSession('S2', 'wpp', '合同.docx');
  await assert.rejects(() => bind.bindDocument({ identity: identity(T1), threadId: T1 }), (error) => {
    assert.equal(error.code, 'AMBIGUOUS_DOCUMENT');
    assert.equal(error.details.onlineCount, 2);
    assert.equal(error.details.documents.length, 2);
    return true;
  });
});

await test('多个文档时指定会话号可以绑定', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  addSession('S2', 'wpp', '合同.docx');
  const res = await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S2' });
  assert.equal(res.sessionId, 'S2');
  assert.equal(res.hostLabel, 'WPS 文字');
  assert.equal(store.sessions.get('S2').binding.threadId, T1);
  assert.equal(store.sessions.get('S1').binding, null);
});

await test('指定了不存在的会话号时报错', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await assert.rejects(() => bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'NOPE' }), (error) => {
    assert.equal(error.code, 'SESSION_NOT_ONLINE');
    return true;
  });
});

console.log('多文档并存与互不干扰');

await test('同一个对话绑第二个文档不会顶掉第一个', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  addSession('S2', 'wpp', '合同.docx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  const res = await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S2' });
  assert.equal(res.sessionId, 'S2');
  assert.equal(store.sessions.get('S1').binding.threadId, T1);
  assert.equal(store.sessions.get('S2').binding.threadId, T1);
  // 绑了两个之后，返回值要提示工具调用必须带 sessionId。
  assert.equal(res.boundCount, 2);
  assert.equal(res.needsSessionId, true);
  assert.match(res.hint, /sessionId/);
});

await test('只绑一个文档时不提示要带 sessionId', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  const res = await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  assert.equal(res.boundCount, 1);
  assert.equal(res.needsSessionId, false);
  assert.equal(res.hint, '');
});

await test('两个对话各自绑不同文档互不影响', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  addSession('S2', 'wpp', '合同.docx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  await bind.bindDocument({ identity: identity(T2), threadId: T2, sessionId: 'S2' });
  const list1 = await bind.listDocuments({ identity: identity(T1), threadId: T1 });
  const list2 = await bind.listDocuments({ identity: identity(T2), threadId: T2 });
  assert.equal(list1.documents.find((d) => d.sessionId === 'S1').boundToThisThread, true);
  assert.equal(list1.documents.find((d) => d.sessionId === 'S2').boundToThisThread, false);
  assert.equal(list2.documents.find((d) => d.sessionId === 'S2').boundToThisThread, true);
  assert.equal(list2.documents.find((d) => d.sessionId === 'S1').boundToThisThread, false);
});

await test('别的对话已经绑定的文档不允许本对话直接顶掉', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ identity: identity(T2), threadId: T2, sessionId: 'S1' });

  await assert.rejects(
    () => bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' }),
    (error) => {
      assert.equal(error.code, 'DOCUMENT_BINDING_OCCUPIED');
      assert.equal(error.status, 409);
      assert.equal(error.details.occupancy, 'other-thread');
      return true;
    },
  );

  // 原绑定必须原样留着，两个对话都不能因此拿到这个文档。
  assert.equal(store.sessions.get('S1').binding.threadId, T2);
  assert.equal(routes.savedAgentThread(store, store.sessions.get('S1'), 'deepseek').threadId, T2);
  const list1 = await bind.listDocuments({ identity: identity(T1), threadId: T1 });
  assert.equal(list1.documents.find((d) => d.sessionId === 'S1').boundToThisThread, false);
});

await test('原对话解绑之后别的对话才能接手', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ identity: identity(T2), threadId: T2, sessionId: 'S1' });
  await bind.unbindDocument({ identity: identity(T2), threadId: T2, sessionId: 'S1' });

  const res = await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  assert.equal(res.ok, true);
  assert.equal(store.sessions.get('S1').binding.threadId, T1);
  assert.equal(routes.savedAgentThread(store, store.sessions.get('S1'), 'deepseek').threadId, T1);
});

await test('同一个对话重复绑定同一个文档不算抢占', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  const res = await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1', threadTitle: '改名' });
  assert.equal(res.ok, true);
  assert.equal(res.boundCount, 1);
  assert.equal(store.sessions.get('S1').binding.threadTitle, '改名');
});

await test('只解一个文档不影响同一对话绑着的其它文档', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  addSession('S2', 'wpp', '合同.docx');
  addSession('S3', 'et', '台账.xlsx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S2' });
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S3' });

  const res = await bind.unbindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S2' });
  assert.equal(res.ok, true);
  assert.equal(res.sessionId, 'S2');
  assert.equal(res.boundCount, 2);
  assert.equal(store.sessions.get('S2').binding, null);
  assert.equal(routes.savedAgentThread(store, store.sessions.get('S2'), 'deepseek'), null);
  // 另外两个的绑定必须原样留着。
  assert.equal(store.sessions.get('S1').binding.threadId, T1);
  assert.equal(store.sessions.get('S3').binding.threadId, T1);
});

await test('解绑一个没绑到本对话的文档报 SESSION_NOT_BOUND 且不动其它绑定', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  addSession('S2', 'wpp', '合同.docx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  await bind.bindDocument({ identity: identity(T2), threadId: T2, sessionId: 'S2' }); // 绑在别的对话上

  await assert.rejects(
    () => bind.unbindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S2' }),
    (error) => {
      assert.equal(error.code, 'SESSION_NOT_BOUND');
      assert.equal(error.status, 409);
      assert.equal(error.details.boundCount, 1);
      return true;
    },
  );
  // 两个文档的绑定都不能被动到。
  assert.equal(store.sessions.get('S1').binding.threadId, T1);
  assert.equal(store.sessions.get('S2').binding.threadId, T2);
});

await test('总览过期：会话离线后按会话解绑仍删掉本对话的记录和面板侧旧绑定', async () => {
  addSession('S1', 'et', '现金流1206.xlsx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  // 文档另存为新名字：旧会话没心跳变离线，但面板总览还按会话号发解绑。
  store.sessions.get('S1').lastSeenAt = new Date(Date.now() - 120000).toISOString();
  addSession('S2', 'et', '现金流1210.xlsx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S2' });

  const res = await bind.unbindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  assert.equal(res.ok, true);
  assert.equal(res.offline, true);
  assert.equal(res.count, 1);
  assert.equal(res.boundCount, 1);
  assert.equal(res.cleared[0].documentName, '现金流1206.xlsx');
  const left = await bind.listThreadBindings({ threadId: T1, identity: identity(T1) });
  assert.deepEqual(left.bindings.map((b) => b.documentName), ['现金流1210.xlsx']);
  // 面板侧的旧绑定也清掉，不留孤儿。
  assert.equal(store.sessions.get('S1').binding, null);
  assert.equal(store.bindings.bindings.some((b) => b.documentKey === '/tmp/S1'), false);
});

await test('离线会话的记录属于别的对话时不删，报 SESSION_OFFLINE', async () => {
  addSession('S2', 'wpp', '合同.docx');
  await bind.bindDocument({ identity: identity(T2), threadId: T2, sessionId: 'S2' });
  store.sessions.get('S2').lastSeenAt = new Date(Date.now() - 120000).toISOString();

  await assert.rejects(
    () => bind.unbindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S2' }),
    (error) => {
      assert.equal(error.code, 'SESSION_OFFLINE');
      assert.equal(error.status, 409);
      return true;
    },
  );
  const mine = await bind.listThreadBindings({ threadId: T2, identity: identity(T2) });
  assert.equal(mine.count, 1);
});

await test('按文档解绑时顺带清掉离线会话的面板侧旧绑定', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  store.sessions.get('S1').lastSeenAt = new Date(Date.now() - 120000).toISOString();
  const overview = await bind.listThreadBindings({ threadId: T1, identity: identity(T1) });
  assert.equal(overview.bindings[0].online, false);

  const res = await bind.unbindDocument({ identity: identity(T1), threadId: T1, documentKey: '/tmp/S1' });
  assert.equal(res.count, 1);
  assert.equal(store.sessions.get('S1').binding, null);
  assert.equal(store.bindings.bindings.length, 0);
});

await test('不给 sessionId 时仍然解掉本对话的全部绑定', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  addSession('S2', 'wpp', '合同.docx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S2' });

  const res = await bind.unbindDocument({ identity: identity(T1), threadId: T1 });
  assert.equal(res.ok, true);
  assert.equal(res.boundCount, 0);
  assert.equal(store.sessions.get('S1').binding, null);
  assert.equal(store.sessions.get('S2').binding, null);
});

console.log('解除绑定');

await test('解除绑定后不再算本对话的文档', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  const res = await bind.unbindDocument({ identity: identity(T1), threadId: T1 });
  assert.equal(res.count, 1);
  assert.equal(res.cleared[0].sessionId, 'S1');
  const list = await bind.listDocuments({ identity: identity(T1), threadId: T1 });
  assert.equal(list.documents[0].boundToThisThread, false);
});

await test('解除时不影响别的对话', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  addSession('S2', 'wpp', '合同.docx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  await bind.bindDocument({ identity: identity(T2), threadId: T2, sessionId: 'S2' });
  await bind.unbindDocument({ identity: identity(T1), threadId: T1 });
  assert.equal((await bind.listDocuments({ identity: identity(T1), threadId: T1 })).documents.every((d) => !d.boundToThisThread), true);
  assert.equal((await bind.listDocuments({ identity: identity(T2), threadId: T2 })).documents.find((d) => d.sessionId === 'S2').boundToThisThread, true);
});

await test('没绑过就解除不报错', async () => {
  const res = await bind.unbindDocument({ identity: identity(T1), threadId: T1 });
  assert.equal(res.ok, true);
  assert.equal(res.count, 0);
});

console.log('调用文档工具');

await test('绑定后文档工具直接走插件自己的命令通道', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  const result = await callViaRunTool('et.read_range', { threadId: T1, address: 'A1:B10' });
  assert.equal(result.ok, true);
  assert.equal(result.sessionId, 'S1');
  assert.equal(result.echo.tool, 'et.read_range');
  assert.equal(result.echo.input.address, 'A1:B10');
});

await test('没绑定就调工具时报出中文说明', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await assert.rejects(() => routes.runTool('et.read_range', { threadId: T1 }, { identity: identity(T1) }), (error) => {
    assert.equal(error.code, 'DEEPSEEK_BOUND_SESSION_NOT_FOUND');
    return true;
  });
});

await test('未知工具名直接拒绝', async () => {
  addSession('S1', 'et', '预算表.xlsx');
  await bind.bindDocument({ identity: identity(T1), threadId: T1, sessionId: 'S1' });
  await assert.rejects(() => routes.runTool('et.no_such_tool', { threadId: T1 }), (error) => {
    assert.equal(error.code, 'TOOL_NOT_FOUND');
    return true;
  });
});

console.log('端口与主机归属（legacyBridge）');

await test('工具族决定文档属于哪一侧', async () => {
  assert.equal(legacy.bridgeIdForHost('et'), 'wps');
  assert.equal(legacy.bridgeIdForHost('wpp'), 'wps');
  assert.equal(legacy.bridgeIdForHost('excel'), 'office');
  assert.equal(legacy.bridgeIdForHost('word'), 'office');
  assert.equal(legacy.bridgeIdForHost('Excel'), 'office');
});

await test('登记的是插件自己的两个端口', async () => {
  const wps = legacy.BRIDGES.find((b) => b.id === 'wps');
  const office = legacy.BRIDGES.find((b) => b.id === 'office');
  assert.equal(wps.base, 'http://127.0.0.1:40260');
  assert.equal(office.base, 'https://localhost:40261');
});

await test('状态展示用的 scheme/host 拆得出来', async () => {
  // statusTool 用 scheme + host + 实际端口拼地址，端口是 index.js 监听起来后才知道的。
  const wps = legacy.BRIDGES.find((b) => b.id === 'wps');
  const office = legacy.BRIDGES.find((b) => b.id === 'office');
  assert.equal(wps.scheme, 'http');
  assert.equal(wps.host, '127.0.0.1');
  assert.equal(office.scheme, 'https');
  assert.equal(office.host, 'localhost');
});

await test('不再有探测端口的函数', async () => {
  // 端口是插件自己开的，就绪与否 index.js 说了算，读 state 比发请求又快又准，
  // 所以 probeBridge 删掉了。这里确认它确实不在了，免得有人以为还能用它做回退。
  assert.equal(typeof legacy.probeBridge, 'undefined');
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

await test('能登记绑定及对账工具并拿到当前对话号', async () => {
  const registered = [];
  const ctx = { get: () => ({ register: (def) => { registered.push(def); return () => {}; } }), workspaceRegistry: {list: () => [{id:'P',path:'/synthetic',title:'P',sessionIds:[T1]}]}, sessionController: {list: async () => ({items:[{sessionId:T1}]})} };
  const off = bind.registerBindTools(ctx);
  assert.deepEqual(registered.map((d) => d.name).sort(), [
    'connector_suite_bind_document',
    'connector_suite_list_documents',
    'connector_suite_reconcile_command',
    'connector_suite_unbind_document',
  ]);

  addSession('S1', 'et', '预算表.xlsx');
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
  addSession('S1', 'et', '预算表.xlsx');
  const bindTool = registered.find((d) => d.name === 'connector_suite_bind_document');
  await assert.rejects(() => bindTool.execute({ sessionId: 'S1' }, {}), /无法确认当前 DeepSeek 对话身份/);
});

await rm(runtimeRoot, { recursive: true, force: true });

console.log(`\n全部通过（${passed} 项）`);
if (failures.length) {
  console.log(`失败 ${failures.length} 项：${failures.join('、')}`);
  process.exit(1);
}
