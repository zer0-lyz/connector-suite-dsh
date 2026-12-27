// 文档写锁并发防覆盖：离线测试，不依赖 DSH、不占端口、不碰本机真实数据。
// 覆盖两层：
//   - 出队层（sessionStore.takeNextCommand）：别人的写锁在 → 不派发（busy + holder）；
//     锁过期 → 越过派发并记 staleLockOverridden；读命令不受锁影响。
//   - 生命周期：锁在派发前获取、终态（settleCommand）和对账（accept / abandon）时释放，
//     UNKNOWN（结果未知）期间不释放。
// 跑法：node --test test/document-lock-contention.test.mjs
import { strict as assert } from 'node:assert';
import { test } from 'node:test';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

// 必须在 import 任何会话/绑定模块之前设好：绑定文件路径与超时在模块顶层就求值了。
const runtimeRoot = await mkdtemp(join(tmpdir(), 'cs-lock-contention-'));
process.env.WPS_CONNECTOR_RUNTIME_ROOT = runtimeRoot;
process.env.WPS_CONNECTOR_BINDINGS_PATH = join(runtimeRoot, 'bindings.json');
process.env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH = join(runtimeRoot, 'agents.json');
// 命令超时压短：UNKNOWN 状态的测试要在几百毫秒内触发超时迁移。
process.env.WPS_CONNECTOR_COMMAND_TIMEOUT_MS = '300';
// 让"登记的地址"这类副作用指到不可能被占用的端口 1。
process.env.WPS_CONNECTOR_BRIDGE_URL = 'http://127.0.0.1:1';
process.env.OFFICE_CONNECTOR_BRIDGE_URL = 'https://localhost:1';

const bindingStore = await import('../bindingStore.js');
const sessionStore = await import('../sessionStore.js');
const toolRunner = await import('../toolRunner.js');
const routes = await import('../routes.js');

const store = routes._store;

const ROOT = 'root-thread';
const PROJECT = 'proj-1';
const DOC = 'doc-1';

const rootIdentity = { threadId: ROOT, threadTitle: '主对话', projectId: PROJECT, projectPath: '/synthetic', projectName: '项目' };

function childIdentity(childId, depth = 1) {
  return {
    ...rootIdentity,
    actingThreadId: childId,
    rootThreadId: ROOT,
    parentSessionId: ROOT,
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

const registerSession = (storeRef, body) => sessionStore.registerSession(storeRef, { commandProtocol: 'execution-id-v1', ...body });

// 给 sessionStore 换上一个带续期计数的 provider 包装：行为与 bindingStore 完全一致，
// 只是记录 renewDocumentLock 被调用了几次，用来断言"执行中确实在续期 / 终态后不再续期"。
let lockRenewCalls = 0;
sessionStore.setDocumentLockProvider({
  peek: bindingStore.peekDocumentLock,
  release: bindingStore.releaseDocumentLock,
  renew: (...args) => {
    lockRenewCalls += 1;
    return bindingStore.renewDocumentLock(...args);
  },
  acquire: bindingStore.acquireDocumentLock,
});

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

const withLockTtl = async (ttlMs, run) => {
  const originalTtl = process.env.WPS_CONNECTOR_DOCUMENT_LOCK_TTL_MS;
  process.env.WPS_CONNECTOR_DOCUMENT_LOCK_TTL_MS = String(ttlMs);
  try {
    await run();
  } finally {
    if (originalTtl === undefined) delete process.env.WPS_CONNECTOR_DOCUMENT_LOCK_TTL_MS;
    else process.env.WPS_CONNECTOR_DOCUMENT_LOCK_TTL_MS = originalTtl;
  }
};

/** 直接入队的写命令没有走 toolRunner，actor 由测试手工补上（与 toolRunner 派发后的形状一致）。 */
function enqueueWrite(session, payload = {}) {
  const command = sessionStore.enqueueCommand(store, session, 'et.write_range', payload, { authScope: `agent:${ROOT}` });
  command.actor = { actingThreadId: payload.__actor || session.sessionId, rootThreadId: ROOT, delegationDepth: 1 };
  delete payload.__actor;
  return command;
}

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

test('别人的写锁在：出队不派发，busy + holder，命令留在队列', () => {
  reset();
  const sessionA = registerSession(store, { sessionId: 'w1', host: 'et', documentKey: DOC, clientId: 'c1' });
  const sessionB = registerSession(store, { sessionId: 'w2', host: 'et', documentKey: DOC, clientId: 'c2' });
  const cmdA = enqueueWrite(sessionA, { __actor: 'child-a', value: 1 });
  const cmdB = enqueueWrite(sessionB, { __actor: 'child-b', value: 2 });
  bindingStore.acquireDocumentLock(store, sessionA, { actingThreadId: 'child-a', rootThreadId: ROOT, delegationDepth: 1 });

  const takenB = sessionStore.takeNextCommand(store, sessionB);
  assert.equal(takenB.command, null, '别人的写锁在时不应派发');
  assert.equal(takenB.busy, true);
  assert.equal(takenB.holder.actingThreadId, 'child-a');
  assert.equal(takenB.holder.rootThreadId, ROOT);
  assert.equal(takenB.holder.delegationDepth, 1);
  assert.ok(takenB.holder.expiresAt, 'holder 应带锁到期时间');
  assert.equal(cmdB.status, 'queued', '命令应留在队列');
  assert.deepEqual(sessionB.queue, [cmdB.commandId]);

  // 持有者自己的命令照常派发，到终态后锁释放，第二个命令放行。
  const takenA = sessionStore.takeNextCommand(store, sessionA);
  assert.ok(takenA.command, '持有者自己的写命令应照常派发');
  assert.equal(cmdA.status, 'dispatched');
  sessionStore.completeCommand(store, cmdA, receiptOf(cmdA, sessionA));
  assert.equal(cmdA.status, 'completed');
  assert.equal(bindingStore.readDocumentLock(store, sessionA), null, '命令到终态后应释放写锁');

  const takenB2 = sessionStore.takeNextCommand(store, sessionB);
  assert.ok(takenB2.command, '前一个写命令终态后，等待的写命令应被派发');
  const cmdB2 = store.commands.get(takenB2.command.commandId);
  assert.equal(cmdB2, cmdB);
  sessionStore.completeCommand(store, cmdB, receiptOf(cmdB, sessionB));
});

test('锁过期：越过派发并记 staleLockOverridden，重新落自己的锁', async () => {
  reset();
  const sessionA = registerSession(store, { sessionId: 'w1', host: 'et', documentKey: DOC, clientId: 'c1' });
  const sessionB = registerSession(store, { sessionId: 'w2', host: 'et', documentKey: DOC, clientId: 'c2' });
  enqueueWrite(sessionA, { __actor: 'child-a', value: 1 });
  const cmdB = enqueueWrite(sessionB, { __actor: 'child-b', value: 2 });

  const originalTtl = process.env.WPS_CONNECTOR_DOCUMENT_LOCK_TTL_MS;
  process.env.WPS_CONNECTOR_DOCUMENT_LOCK_TTL_MS = '1';
  try {
    bindingStore.acquireDocumentLock(store, sessionA, { actingThreadId: 'child-a', rootThreadId: ROOT, delegationDepth: 1 });
  } finally {
    if (originalTtl === undefined) delete process.env.WPS_CONNECTOR_DOCUMENT_LOCK_TTL_MS;
    else process.env.WPS_CONNECTOR_DOCUMENT_LOCK_TTL_MS = originalTtl;
  }
  await new Promise((resolve) => setTimeout(resolve, 10));

  const takenB = sessionStore.takeNextCommand(store, sessionB);
  assert.ok(takenB.command, '锁过期后应允许派发');
  assert.equal(cmdB.staleLockOverridden, true);
  const logEntry = (cmdB.dispatchLog || []).find((entry) => entry.event === 'stale-lock-overridden');
  assert.ok(logEntry, '应有 stale-lock-overridden 日志');

  // 越过过期的锁后应补一把自己的锁，执行期间继续互斥，终态时释放。
  const lock = bindingStore.readDocumentLock(store, sessionB);
  assert.ok(lock, '越过过期锁后应重新落锁');
  assert.equal(lock.holderThreadId, 'child-b');
  sessionStore.completeCommand(store, cmdB, receiptOf(cmdB, sessionB));
  assert.equal(bindingStore.readDocumentLock(store, sessionB), null, '终态后重新落的锁也要释放');
});

test('读命令不受写锁影响', () => {
  reset();
  const sessionA = registerSession(store, { sessionId: 'w1', host: 'et', documentKey: DOC, clientId: 'c1' });
  const sessionB = registerSession(store, { sessionId: 'w2', host: 'et', documentKey: DOC, clientId: 'c2' });
  bindingStore.acquireDocumentLock(store, sessionA, { actingThreadId: 'child-a', rootThreadId: ROOT, delegationDepth: 1 });

  const readCommand = sessionStore.enqueueCommand(store, sessionB, 'et.read_range', { address: 'A1' });
  const taken = sessionStore.takeNextCommand(store, sessionB);
  assert.ok(taken.command, '读命令不应被别人的写锁挡住');
  assert.equal(taken.command.commandId, readCommand.commandId);
  sessionStore.completeCommand(store, readCommand, receiptOf(readCommand, sessionB));
  // 读命令不释放写锁：锁仍归 child-a。
  const lock = bindingStore.readDocumentLock(store, sessionA);
  assert.equal(lock.holderThreadId, 'child-a');
});

test('两个派发方并发写同一文档：第二个 DOCUMENT_BUSY，第一个终态前锁一直在', async () => {
  reset();
  const session = sessionStore.registerSession(store, {
    sessionId: DOC, host: 'wpp', documentName: `${DOC}.docx`, documentKey: `/tmp/${DOC}`, commandProtocol: 'execution-id-v1',
  });
  bindingStore.saveAgentThread(store, session, 'deepseek', { threadId: ROOT, projectId: PROJECT });

  const first = toolRunner.dispatchToAgentSession(store, 'wpp.write_table_cell', { tableIndex: 0, row: 1, text: 'A' }, childIdentity('child-a'));
  first.catch(() => {});
  await new Promise((resolve) => setImmediate(resolve));
  const lock = bindingStore.readDocumentLock(store, session);
  assert.equal(lock.holderThreadId, 'child-a', '派发前应拿到写锁');

  await assert.rejects(
    () => toolRunner.dispatchToAgentSession(store, 'wpp.write_table_cell', { tableIndex: 0, row: 2, text: 'B' }, childIdentity('child-b')),
    (error) => error.code === 'DOCUMENT_BUSY' && error.status === 409,
  );
  assert.equal(store.commands.size, 1, '被拒的写不应入队');
  assert.equal(bindingStore.readDocumentLock(store, session).holderThreadId, 'child-a', '第二个被拒后第一个的锁应仍在');

  const taken = sessionStore.takeNextCommand(store, session);
  const command = store.commands.get(taken.command.commandId);
  sessionStore.completeCommand(store, command, receiptOf(command, session));
  const result = await first;
  assert.equal(result.ok, true);
  assert.equal(bindingStore.readDocumentLock(store, session), null, '第一个写命令终态后应释放写锁');
});

test('UNKNOWN 期间不放锁；对账 abandon 后释放', async () => {
  reset();
  const session = sessionStore.registerSession(store, {
    sessionId: DOC, host: 'wpp', documentName: `${DOC}.docx`, documentKey: `/tmp/${DOC}`, commandProtocol: 'execution-id-v1',
  });
  bindingStore.saveAgentThread(store, session, 'deepseek', { threadId: ROOT, projectId: PROJECT });

  const pending = toolRunner.dispatchToAgentSession(store, 'wpp.write_table_cell', { tableIndex: 0, row: 1, text: 'A' }, childIdentity('child-a'));
  pending.catch(() => {});
  const taken = sessionStore.takeNextCommand(store, session);
  const command = store.commands.get(taken.command.commandId);

  await assert.rejects(pending, (error) => error.code === 'COMMAND_TIMEOUT', '派发中的命令应超时迁移为 UNKNOWN');
  assert.equal(command.status, 'unknown');
  assert.equal(command.error.details.phase, 'dispatched');

  const lock = bindingStore.readDocumentLock(store, session);
  assert.ok(lock, 'UNKNOWN 且未对账的命令不放锁');
  assert.equal(lock.holderThreadId, 'child-a');

  await assert.rejects(
    async () => sessionStore.reconcileLateReceipt(store, command, { decision: 'abandon', reason: '离线' }),
    (error) => error.code === 'RECONCILE_UNSAFE_ABANDON',
  );
  assert.ok(bindingStore.readDocumentLock(store, session), '不安全的 abandon 不应释放锁');

  const result = sessionStore.reconcileLateReceipt(store, command, { decision: 'abandon', reason: '人工核实原执行进程已结束', confirmedStopped: true });
  assert.equal(result.writeLockReleased, true);
  assert.equal(bindingStore.readDocumentLock(store, session), null, '对账 abandon 后应释放文档写锁');
});

test('UNKNOWN 迟到回执自动对账 accept 后释放锁', async () => {
  reset();
  const session = sessionStore.registerSession(store, {
    sessionId: DOC, host: 'wpp', documentName: `${DOC}.docx`, documentKey: `/tmp/${DOC}`, commandProtocol: 'execution-id-v1',
  });
  bindingStore.saveAgentThread(store, session, 'deepseek', { threadId: ROOT, projectId: PROJECT });

  const pending = toolRunner.dispatchToAgentSession(store, 'wpp.write_table_cell', { tableIndex: 0, row: 1, text: 'A' }, childIdentity('child-a'));
  pending.catch(() => {});
  const taken = sessionStore.takeNextCommand(store, session);
  const command = store.commands.get(taken.command.commandId);

  await assert.rejects(pending, { code: 'COMMAND_TIMEOUT' });
  assert.equal(command.status, 'unknown');
  assert.ok(bindingStore.readDocumentLock(store, session), 'UNKNOWN 期间锁仍在');

  const result = sessionStore.submitReceipt(store, command, receiptOf(command, session));
  assert.equal(result.autoReconciled, true);
  assert.equal(bindingStore.readDocumentLock(store, session), null, '迟到回执自动对账 accept 后应释放文档写锁');
});

test('执行中的写命令周期性续期：超过 TTL 后锁仍在，其他会话写命令仍被 DOCUMENT_BUSY 拒绝，终态后释放且不再续期', async () => {
  reset();
  lockRenewCalls = 0;
  const session = sessionStore.registerSession(store, {
    sessionId: DOC, host: 'wpp', documentName: `${DOC}.docx`, documentKey: `/tmp/${DOC}`, commandProtocol: 'execution-id-v1',
  });
  bindingStore.saveAgentThread(store, session, 'deepseek', { threadId: ROOT, projectId: PROJECT });

  await withLockTtl(3000, async () => {
    // 直接入队 + 派发且不挂等待方：模拟加载项执行超过 TTL 的长写命令；
    // 另一发起人的写入走真实 dispatchToAgentSession 验证互斥。
    // TTL 3 秒 → 续期间隔 1 秒；命令执行 3.5 秒，超过整把 TTL。
    const cmdA = sessionStore.enqueueCommand(store, session, 'wpp.write_table_cell', { tableIndex: 0, row: 1, text: 'A' }, { authScope: `agent:${ROOT}` });
    cmdA.actor = childIdentity('child-a');
    bindingStore.acquireDocumentLock(store, session, { actingThreadId: 'child-a', rootThreadId: ROOT, delegationDepth: 1 });
    const takenA = sessionStore.takeNextCommand(store, session);
    assert.ok(takenA.command, '写命令应派发');
    assert.equal(cmdA.status, 'dispatched');
    assert.ok(cmdA.documentLockRenewTimer, '派发后应有续期定时器在跑');

    await sleep(3500);

    const lock = bindingStore.readDocumentLock(store, session);
    assert.ok(lock, '执行超过 TTL 后锁应仍在（周期续期生效）');
    assert.equal(lock.holderThreadId, 'child-a');
    assert.ok(lockRenewCalls >= 3, `派发 1 次续期 + 执行期间应多次续期，实际 ${lockRenewCalls} 次`);

    // 另一个发起人对同一文档的写命令：互斥仍生效，被拒为 DOCUMENT_BUSY，不入队。
    await assert.rejects(
      () => toolRunner.dispatchToAgentSession(store, 'wpp.write_table_cell', { tableIndex: 0, row: 2, text: 'B' }, childIdentity('child-b')),
      (error) => error.code === 'DOCUMENT_BUSY' && error.status === 409,
      '执行超过 TTL 的写命令应继续挡住其他发起人的写命令',
    );
    assert.equal(store.commands.size, 1, '被 DOCUMENT_BUSY 拒绝的写不应入队');

    // 终态：锁释放、续期定时器被清理，之后不再续期。
    const renewCallsBeforeSettle = lockRenewCalls;
    sessionStore.completeCommand(store, cmdA, receiptOf(cmdA, session));
    assert.equal(cmdA.status, 'completed');
    assert.equal(cmdA.documentLockRenewTimer, null, '终态后续期定时器句柄应被清理');
    assert.equal(bindingStore.readDocumentLock(store, session), null, '终态后应释放写锁');

    await sleep(1300); // 超过一个续期间隔（1000ms）
    assert.equal(lockRenewCalls, renewCallsBeforeSettle, '终态后不应再有任何续期');

    await sleep(1300); // 超过一个续期间隔（1000ms）
    assert.equal(lockRenewCalls, renewCallsBeforeSettle, '终态后不应再有任何续期');

    // 锁释放后，另一发起人的写命令可以正常派发并执行。
    const pendingB = toolRunner.dispatchToAgentSession(store, 'wpp.write_table_cell', { tableIndex: 0, row: 2, text: 'B' }, childIdentity('child-b'));
    const takenB = sessionStore.takeNextCommand(store, session);
    assert.ok(takenB.command, '前一个写命令终态后，其他发起人的写命令应能派发');
    const commandB = store.commands.get(takenB.command.commandId);
    sessionStore.completeCommand(store, commandB, receiptOf(commandB, session));
    const resultB = await pendingB;
    assert.equal(resultB.ok, true);
    assert.equal(bindingStore.readDocumentLock(store, session), null);
  });
});

test('终态各退出路径都清掉续期定时器：成功、失败、UNKNOWN 超时', async () => {
  reset();
  lockRenewCalls = 0;
  const session = registerSession(store, { sessionId: 'w1', host: 'et', documentKey: DOC, clientId: 'c1' });
  await withLockTtl(3000, async () => {
    // 成功路径
    const cmdOk = enqueueWrite(session, { __actor: 'child-ok', value: 1 });
    bindingStore.acquireDocumentLock(store, session, { actingThreadId: 'child-ok', rootThreadId: ROOT, delegationDepth: 1 });
    sessionStore.takeNextCommand(store, session);
    assert.ok(cmdOk.documentLockRenewTimer, '派发后应有续期定时器在跑');
    sessionStore.completeCommand(store, cmdOk, receiptOf(cmdOk, session));
    assert.equal(cmdOk.documentLockRenewTimer, null, '成功终态后定时器应清理');

    // 失败路径
    const cmdFail = enqueueWrite(session, { __actor: 'child-fail', value: 2 });
    bindingStore.acquireDocumentLock(store, session, { actingThreadId: 'child-fail', rootThreadId: ROOT, delegationDepth: 1 });
    sessionStore.takeNextCommand(store, session);
    sessionStore.completeCommand(store, cmdFail, {
      sessionId: session.sessionId, documentKey: session.documentKey,
      executionId: cmdFail.executionId, toolName: cmdFail.toolName,
      ok: false, error: { code: 'COMMAND_FAILED', message: 'boom' },
    });
    assert.equal(cmdFail.status, 'failed');
    assert.equal(cmdFail.documentLockRenewTimer, null, '失败终态后定时器应清理');

    // UNKNOWN 路径：等待结束（超时迁移 unknown）后定时器清理，但锁按既有规则保持。
    const cmdUnknown = enqueueWrite(session, { __actor: 'child-unknown', value: 3 });
    bindingStore.acquireDocumentLock(store, session, { actingThreadId: 'child-unknown', rootThreadId: ROOT, delegationDepth: 1 });
    sessionStore.takeNextCommand(store, session);
    const pending = sessionStore.waitForCommand(cmdUnknown);
    await assert.rejects(pending, { code: 'COMMAND_TIMEOUT' });
    assert.equal(cmdUnknown.status, 'unknown');
    assert.equal(cmdUnknown.documentLockRenewTimer, null, 'UNKNOWN（等待结束）后定时器应清理');
    assert.ok(bindingStore.readDocumentLock(store, session), 'UNKNOWN 未对账时锁按既有规则保持');

    // 之后不再有任何续期（超过一个续期间隔 1000ms）。
    const renewCallsBefore = lockRenewCalls;
    await sleep(1200);
    assert.equal(lockRenewCalls, renewCallsBefore, '三个命令都到终态/等待结束后不应再续期');
  });
});

test('续期失败不让命令失败，但留 dispatchLog 诊断记录', async () => {
  reset();
  lockRenewCalls = 0;
  const session = registerSession(store, { sessionId: 'w1', host: 'et', documentKey: DOC, clientId: 'c1' });
  await withLockTtl(3000, async () => {
    const cmd = enqueueWrite(session, { __actor: 'child-a', value: 1 });
    bindingStore.acquireDocumentLock(store, session, { actingThreadId: 'child-a', rootThreadId: ROOT, delegationDepth: 1 });

    // 换上一个"续期必失败"的 provider，模拟锁被 TTL 收回且补锁也失败。
    sessionStore.setDocumentLockProvider({
      peek: bindingStore.peekDocumentLock,
      release: bindingStore.releaseDocumentLock,
      renew: () => false,
      acquire: () => { throw { code: 'DOCUMENT_BUSY', message: 'simulated' }; },
    });
    try {
      sessionStore.takeNextCommand(store, session);
      assert.equal(cmd.status, 'dispatched');
      await sleep(1100); // 等一次续期 tick（TTL 3s → 间隔 1s）
      assert.equal(cmd.status, 'dispatched', '续期失败不应改变命令状态');
      const entry = (cmd.dispatchLog || []).find((item) => item.event === 'document-lock-renew-failed');
      assert.ok(entry, '续期失败应留 dispatchLog 诊断记录');
      assert.equal(entry.reason, 'DOCUMENT_BUSY');
    } finally {
      sessionStore.setDocumentLockProvider({
        peek: bindingStore.peekDocumentLock,
        release: bindingStore.releaseDocumentLock,
        renew: (...args) => { lockRenewCalls += 1; return bindingStore.renewDocumentLock(...args); },
        acquire: bindingStore.acquireDocumentLock,
      });
      sessionStore.completeCommand(store, cmd, receiptOf(cmd, session));
      assert.equal(cmd.documentLockRenewTimer, null, '收尾时定时器应清理干净');
    }
  });
});
