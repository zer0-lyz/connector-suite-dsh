// 桥接队列状态机 / 回执幂等 / 幂等键 / 结果淘汰 的回归测试。
// 全部用合成会话和合成命令，不碰真实文档、真实加载项和磁盘绑定。
import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  createStore, registerSession as registerRawSession, enqueueCommand, waitForCommand,
  takeNextCommand, submitReceipt as submitRawReceipt, reconcileLateReceipt,
  publicSession, pruneCommands, config, COMMAND_STATUS,
  commandIsActive, commandHoldsWriteLock, canonicalRequestDigest, buildIdempotencyKey,
} from '../sessionStore.js';

const registration = { sessionId: 'synthetic-session', host: 'et', documentKey: 'synthetic-document' };
const registerSession = (store, body, options) => registerRawSession(store, { commandProtocol: 'execution-id-v1', ...body }, options);
const submitReceipt = (store, command, body) => submitRawReceipt(store, command, {
  ...(command.executionId ? { sessionId: command.sessionId, documentKey: command.target.documentKey, executionId: command.executionId } : {}),
  ...body,
});
const completeCommand = (store, command, body) => submitReceipt(store, command, body).status;

/** 临时改配置，测完还原，避免测试之间互相污染。 */
async function withConfig(patch, run) {
  const saved = {};
  for (const [key, value] of Object.entries(patch)) {
    saved[key] = config[key];
    config[key] = value;
  }
  try { return await run(); } finally {
    for (const [key, value] of Object.entries(saved)) config[key] = value;
  }
}

const enqueueIdempotent = (store, session, toolName, input, authScope = 'binding:synthetic') =>
  enqueueCommand(store, session, toolName, input, { authScope });

// ── 既有回归（按新状态机更新断言）───────────────────────────────────────

test('expired, cancelled and missing queue entries are never delivered', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const expired = enqueueCommand(store, session, 'et.write_range', {});
  await assert.rejects(waitForCommand(expired, 5), { code: 'COMMAND_TIMEOUT' });
  const cancelled = enqueueCommand(store, session, 'et.write_range', {});
  cancelled.status = 'cancelled';
  const requested = enqueueCommand(store, session, 'et.write_range', {});
  requested.cancelRequested = true;
  session.queue.push('missing');
  const valid = enqueueCommand(store, session, 'et.read_range', {});
  assert.equal(takeNextCommand(store, session).command.commandId, valid.commandId);
  // 未领用超时必须落成 cancelled：它绝不能再被派发出去。
  assert.equal(expired.status, COMMAND_STATUS.CANCELLED);
  assert.equal(expired.error.details.phase, 'queued');
  assert.equal(expired.error.details.replay, false);
  assert.equal(cancelled.status, 'cancelled');
  assert.equal(session.queue.length, 0);
});

test('same-id registration preserves dispatched and unknown in-flight exclusion', async () => {
  const store = createStore();
  let session = registerSession(store, registration);
  const first = enqueueCommand(store, session, 'et.write_range', {});
  const wait = waitForCommand(first, 5);
  assert.equal(takeNextCommand(store, session).command.commandId, first.commandId);
  assert.equal(first.status, COMMAND_STATUS.DISPATCHED);
  session = registerSession(store, registration);
  const second = enqueueCommand(store, session, 'et.write_range', {});
  assert.equal(publicSession(store, session).commandPump.inFlightCommandId, first.commandId);
  assert.deepEqual(takeNextCommand(store, session), { command: null, busy: true });
  await assert.rejects(wait, { code: 'COMMAND_TIMEOUT' });
  assert.equal(first.status, COMMAND_STATUS.UNKNOWN);
  session = registerSession(store, registration);
  // 已派发超时之后写锁必须一直占着：换会话号重注册也不能把锁洗掉。
  assert.deepEqual(takeNextCommand(store, session), { command: null, busy: true });
  completeCommand(store, first, { ok: true, result: { synthetic: true } });
  // 迟到回执只记账，不改写已经返回的 unknown；身份匹配时自动对账。
  assert.equal(first.status, COMMAND_STATUS.UNKNOWN);
  assert.equal(first.reconciled.status, COMMAND_STATUS.COMPLETED);
  assert.equal(first.status, COMMAND_STATUS.UNKNOWN);
  assert.equal(commandHoldsWriteLock(first), false);
  assert.equal(takeNextCommand(store, session).command.commandId, second.commandId);
});

test('long-poll wait wakes on enqueue and times out cleanly', async () => {
  const { waitForNextCommand } = await import('../sessionStore.js');
  const store = createStore();
  const session = registerSession(store, registration);
  const waiter = waitForNextCommand(store, session, 500);
  const command = enqueueCommand(store, session, 'et.read_range', {});
  const taken = await waiter;
  assert.equal(taken.command.commandId, command.commandId);
  completeCommand(store, command, { ok: true, result: { ok: true } });
  const timed = await waitForNextCommand(store, session, 10);
  assert.equal(timed.command, null);
  assert.equal(timed.waitTimedOut, true);
});

test('late result after timeout is recorded in its own ledger without replay', async () => {
  const store = createStore();
  let session = registerSession(store, registration);
  const command = enqueueCommand(store, session, 'et.write_range', {});
  const wait = waitForCommand(command, 5);
  assert.equal(takeNextCommand(store, session).command.commandId, command.commandId);
  await assert.rejects(wait, (error) => error.code === 'COMMAND_TIMEOUT'
    && error.details.phase === 'dispatched'
    && error.details.replay === false
    && error.details.status === COMMAND_STATUS.UNKNOWN);
  session = registerSession(store, registration);
  assert.deepEqual(takeNextCommand(store, session), { command: null, busy: true });
  const outcome = submitReceipt(store, command, { ok: true, result: { late: true } });
  // 结论已经返回给调用方：状态不能被改写成 completed，结果也不能写进 command.result。
  assert.equal(outcome.late, true);
  assert.equal(command.status, COMMAND_STATUS.UNKNOWN);
  assert.equal(command.result, undefined);
  assert.equal(command.lateResult, true);
  assert.equal(command.lateReceipts.length, 1);
  assert.deepEqual(command.lateReceipts[0].result, { late: true });
  session = store.sessions.get(session.sessionId);
  assert.equal(session.queue.length, 0);
  assert.equal(outcome.autoReconciled, true);
  assert.deepEqual(takeNextCommand(store, session), { command: null });
  assert.equal(store.commands.get(command.commandId).lateReceipts[0].result.late, true);
});

// ── 状态机 ──────────────────────────────────────────────────────────────

test('undispatched timeout cancels the command and it is never dispatched afterwards', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const command = enqueueCommand(store, session, 'et.write_range', { address: 'A1' });
  await assert.rejects(waitForCommand(command, 5), { code: 'COMMAND_TIMEOUT' });
  assert.equal(command.status, COMMAND_STATUS.CANCELLED);
  assert.equal(commandIsActive(command), false);
  assert.equal(commandHoldsWriteLock(command), false);
  // 队列里只剩它也不能再发出去。
  const taken = takeNextCommand(store, session);
  assert.equal(taken.command, null);
  assert.equal(session.inFlightCommandId, '');
});

test('queue sweep cancels commands nobody picked up before the timeout', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const stale = enqueueCommand(store, session, 'et.write_range', {});
  const fresh = enqueueCommand(store, session, 'et.read_range', {});
  stale.createdAt = new Date(Date.now() - config.commandTimeoutMs - 1000).toISOString();
  pruneCommands(store);
  assert.equal(stale.status, COMMAND_STATUS.CANCELLED);
  assert.equal(stale.error.details.phase, 'queued');
  assert.equal(fresh.status, COMMAND_STATUS.QUEUED);
  assert.equal(takeNextCommand(store, session).command.commandId, fresh.commandId);
});

test('dispatched timeout keeps the write lock until an explicit reconciliation', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const command = enqueueCommand(store, session, 'et.write_range', {});
  const wait = waitForCommand(command, 5);
  takeNextCommand(store, session);
  await assert.rejects(wait, { code: 'COMMAND_TIMEOUT' });
  assert.equal(command.status, COMMAND_STATUS.UNKNOWN);
  assert.equal(commandHoldsWriteLock(command), true);
  assert.deepEqual(takeNextCommand(store, session), { command: null, busy: true });

  // 上层收到 unknown 后新命令必须快速拒绝，不得排队。
  assert.throws(() => enqueueCommand(store, session, 'et.write_range', { address: 'B2' }), { code: 'COMMAND_OUTCOME_UNKNOWN' });
  assert.deepEqual(takeNextCommand(store, session), { command: null, busy: true });
  assert.equal(session.queue.length, 0);
  assert.throws(() => reconcileLateReceipt(store, command, { decision: 'abandon', reason: '宿主已确认未执行' }), { code: 'RECONCILE_UNSAFE_ABANDON' });
  assert.equal(commandHoldsWriteLock(command), true);
  submitReceipt(store, command, { ok: true, result: { wrote: true } });
  const reconciled = reconcileLateReceipt(store, command, { decision: 'accept' });
  assert.equal(reconciled.writeLockReleased, true);
  assert.equal(command.status, COMMAND_STATUS.UNKNOWN);
  const follow = enqueueCommand(store, session, 'et.write_range', { address: 'B2' });
  assert.equal(takeNextCommand(store, session).command.commandId, follow.commandId);
});

test('reconciliation is refused when the session now points at another document', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const command = enqueueCommand(store, session, 'et.write_range', {});
  const wait = waitForCommand(command, 5);
  takeNextCommand(store, session);
  await assert.rejects(wait, { code: 'COMMAND_TIMEOUT' });
  session.documentKey = 'another-document';
  session.documentIdentity = { fullPath: '/tmp/another-document' };
  const receipt = submitReceipt(store, command, { ok: true, result: { wrote: true } });
  assert.equal(receipt.autoReconciled, false);
  assert.equal(receipt.reconcileError, 'RECONCILE_SESSION_MISMATCH');
  assert.throws(
    () => reconcileLateReceipt(store, command, { decision: 'accept' }),
    (error) => error.code === 'RECONCILE_SESSION_MISMATCH' && error.status === 409,
  );
  // 身份对不上就继续锁着，绝不把别的文档的结果记到这条命令上。
  assert.equal(commandHoldsWriteLock(command), true);
  assert.deepEqual(takeNextCommand(store, session), { command: null, busy: true });

  session.documentKey = registration.documentKey;
  session.documentIdentity = null;
  reconcileLateReceipt(store, command, { decision: 'accept' });
  assert.equal(command.reconciled.status, COMMAND_STATUS.COMPLETED);
  assert.deepEqual(command.reconciled.result, { wrote: true });
  assert.equal(command.status, COMMAND_STATUS.UNKNOWN);
});

test('reconciliation requires an unknown command and identical retry is idempotent', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const done = enqueueCommand(store, session, 'et.read_range', {});
  takeNextCommand(store, session);
  submitReceipt(store, done, { ok: true, result: {} });
  assert.throws(() => reconcileLateReceipt(store, done, { decision: 'accept' }), { code: 'RECONCILE_NOT_APPLICABLE' });

  const unknown = enqueueCommand(store, session, 'et.write_range', {});
  const wait = waitForCommand(unknown, 5);
  takeNextCommand(store, session);
  await assert.rejects(wait, { code: 'COMMAND_TIMEOUT' });
  assert.throws(() => reconcileLateReceipt(store, unknown, { decision: 'accept' }), { code: 'RECONCILE_RECEIPT_NOT_FOUND' });
  submitReceipt(store, unknown, { ok: false, error: { code: 'HOST_ERROR', message: 'boom' } });
  reconcileLateReceipt(store, unknown, { decision: 'accept' });
  assert.equal(unknown.reconciled.status, COMMAND_STATUS.FAILED);
  assert.equal(reconcileLateReceipt(store, unknown, { decision: 'accept' }).duplicate, true);
  assert.throws(() => reconcileLateReceipt(store, unknown, { decision: 'abandon' }), { code: 'RECONCILE_ALREADY_DONE' });
});

// ── 回执幂等 ────────────────────────────────────────────────────────────

test('resending the same receipt is idempotent and never re-runs the host write', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const command = enqueueCommand(store, session, 'et.write_range', { address: 'A1' });
  const wait = waitForCommand(command, 500);
  takeNextCommand(store, session);

  const first = submitReceipt(store, command, { ok: true, result: { rows: 1 } });
  assert.deepEqual(first, { status: COMMAND_STATUS.COMPLETED, duplicate: false, late: false });
  const completedAt = command.completedAt;
  // 键顺序不同但内容相同：仍然是"同一份回执"。
  const again = submitReceipt(store, command, { result: { rows: 1 }, ok: true });
  assert.deepEqual(again, { status: COMMAND_STATUS.COMPLETED, duplicate: true, late: false });
  assert.equal(command.completedAt, completedAt);
  assert.deepEqual(command.result, { rows: 1 });
  assert.equal(command.lateReceipts.length, 0);
  assert.deepEqual(await wait, { rows: 1 });
  assert.equal(session.inFlightCommandId, '');
});

test('a conflicting receipt is rejected and never rewrites the recorded outcome', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const command = enqueueCommand(store, session, 'et.write_range', { address: 'A1' });
  waitForCommand(command, 500).catch(() => {});
  takeNextCommand(store, session);
  submitReceipt(store, command, { ok: true, result: { rows: 1 } });
  assert.throws(
    () => submitReceipt(store, command, { ok: true, result: { rows: 999 } }),
    (error) => error.code === 'RECEIPT_CONFLICT' && error.status === 409,
  );
  assert.equal(command.status, COMMAND_STATUS.COMPLETED);
  assert.deepEqual(command.result, { rows: 1 });
});

test('a receipt for a command that was never dispatched cancels it instead of letting it run later', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const command = enqueueCommand(store, session, 'et.write_range', { address: 'A1' });
  const wait = waitForCommand(command, 500);
  const outcome = submitReceipt(store, command, { ok: true, result: { rows: 1 } });
  assert.equal(outcome.late, true);
  assert.equal(command.status, COMMAND_STATUS.CANCELLED);
  assert.equal(command.error.code, 'RECEIPT_WITHOUT_DISPATCH');
  await assert.rejects(wait, { code: 'RECEIPT_WITHOUT_DISPATCH' });
  // 绝不能既"回执过一次"又"之后被派发一次"。
  assert.equal(takeNextCommand(store, session).command, null);
});

test('a receipt claiming another session, document or tool is refused', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const cases = [
    [{ ok: true, result: {}, sessionId: 'other-session' }, 'COMMAND_SESSION_MISMATCH'],
    [{ ok: true, result: {}, documentKey: 'other-document' }, 'COMMAND_DOCUMENT_MISMATCH'],
    [{ ok: true, result: {}, toolName: 'et.read_range' }, 'COMMAND_TOOL_MISMATCH'],
  ];
  for (const [body, code] of cases) {
    const command = enqueueCommand(store, session, 'et.write_range', {});
    waitForCommand(command, 500).catch(() => {});
    takeNextCommand(store, session);
    assert.throws(() => submitReceipt(store, command, body), (error) => error.code === code && error.status === 409);
    assert.equal(command.status, COMMAND_STATUS.DISPATCHED);
    submitReceipt(store, command, { ok: true, result: { ok: true } });
  }
});

// ── 幂等键 ──────────────────────────────────────────────────────────────

test('the idempotency key binds auth scope, session, document, tool, request id and payload digest', () => {
  const base = {
    authScope: 'binding:p1', sessionId: 's1', documentKey: 'd1',
    toolName: 'et.write_range', requestId: 'r1', digest: 'x'.repeat(64),
  };
  const key = buildIdempotencyKey(base);
  assert.match(key, /^[0-9a-f]{64}$/);
  assert.equal(buildIdempotencyKey({ ...base }), key);
  for (const field of Object.keys(base)) {
    assert.notEqual(buildIdempotencyKey({ ...base, [field]: `${base[field]}-other` }), key, field);
  }
  assert.throws(() => buildIdempotencyKey({ ...base, authScope: '' }), { code: 'INVALID_ARGUMENT' });
  assert.equal(canonicalRequestDigest({ a: 1, b: [2, { c: 3 }] }), canonicalRequestDigest({ b: [2, { c: 3 }], a: 1 }));
  assert.notEqual(canonicalRequestDigest({ a: 1 }), canonicalRequestDigest({ a: '1' }));
  assert.throws(() => canonicalRequestDigest((() => { const o = {}; o.self = o; return o; })()), { code: 'INVALID_ARGUMENT' });
});

test('the same key with the same payload reuses the in-flight command and its result', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const first = enqueueIdempotent(store, session, 'et.write_range', { address: 'A1', requestId: 'req-1' });
  const second = enqueueIdempotent(store, session, 'et.write_range', { address: 'A1', requestId: 'req-1' });
  assert.equal(second.commandId, first.commandId);
  assert.equal(store.commands.size, 1);
  assert.equal(session.queue.length, 1);
  // requestId 不能下发给宿主。
  assert.equal(Object.hasOwn(first.input, 'requestId'), false);
  assert.equal(Object.hasOwn(first.input, 'idempotencyKey'), false);

  const waitA = waitForCommand(first, 500);
  const waitB = waitForCommand(second, 500);
  takeNextCommand(store, session);
  submitReceipt(store, first, { ok: true, result: { rows: 1 } });
  assert.deepEqual(await waitA, { rows: 1 });
  assert.deepEqual(await waitB, { rows: 1 });
  assert.equal(second.dedupeHits, 1);

  // 已完成之后再用同一个键重试：直接复用结果，不再入队、不再派发。
  const third = enqueueIdempotent(store, session, 'et.write_range', { address: 'A1', requestId: 'req-1' });
  assert.equal(third.commandId, first.commandId);
  assert.deepEqual(await waitForCommand(third, 50), { rows: 1 });
  assert.equal(takeNextCommand(store, session).command, null);
});

test('the same key with a different payload is refused instead of silently replayed', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  enqueueIdempotent(store, session, 'et.write_range', { address: 'A1', requestId: 'req-1' });
  assert.throws(
    () => enqueueIdempotent(store, session, 'et.write_range', { address: 'A2', requestId: 'req-1' }),
    (error) => error.code === 'IDEMPOTENCY_CONFLICT' && error.status === 409,
  );
  assert.equal(store.commands.size, 1);
  assert.equal(session.queue.length, 1);
});

test('auth scope and document distinguish calls, tool changes conflict', () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const other = registerSession(store, { sessionId: 'other-session', host: 'et', documentKey: 'other-document' });
  const input = { address: 'A1', requestId: 'req-1' };
  const base = enqueueIdempotent(store, session, 'et.write_range', input);
  assert.notEqual(enqueueIdempotent(store, session, 'et.write_range', input, 'binding:other').commandId, base.commandId);
  assert.notEqual(enqueueIdempotent(store, other, 'et.write_range', input).commandId, base.commandId);
  assert.throws(() => enqueueIdempotent(store, session, 'et.read_range', input), { code: 'IDEMPOTENCY_CONFLICT' });
  assert.equal(store.commands.size, 3);
});

test('without a stable request id nothing is de-duplicated and no auth scope is required', () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const a = enqueueCommand(store, session, 'et.write_range', { address: 'A1' });
  const b = enqueueCommand(store, session, 'et.write_range', { address: 'A1' });
  assert.notEqual(a.commandId, b.commandId);
  assert.equal(a.dedupe, undefined);
  assert.throws(
    () => enqueueCommand(store, session, 'et.write_range', { address: 'A1', requestId: 'req-1' }),
    { code: 'INVALID_ARGUMENT' },
  );
  assert.throws(
    () => enqueueIdempotent(store, session, 'et.write_range', { address: 'A1', requestId: 'req-1', idempotencyKey: 'req-2' }),
    { code: 'INVALID_ARGUMENT' },
  );
  assert.throws(
    () => enqueueIdempotent(store, session, 'et.write_range', { address: 'A1', requestId: 42 }),
    { code: 'INVALID_ARGUMENT' },
  );
});

test('concurrent callers with the same key enqueue exactly one command', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const commands = await Promise.all(Array.from({ length: 8 }, () => Promise.resolve().then(
    () => enqueueIdempotent(store, session, 'et.write_range', { address: 'A1', requestId: 'req-concurrent' }),
  )));
  assert.equal(new Set(commands.map((command) => command.commandId)).size, 1);
  assert.equal(store.commands.size, 1);
  assert.equal(session.queue.length, 1);
  assert.equal(commands[7].dedupeHits, 7);
});

// ── 淘汰 ────────────────────────────────────────────────────────────────

test('results are evicted by TTL, count and bytes, never touching in-flight or write-locked commands', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const finished = [];
  for (let index = 0; index < 4; index += 1) {
    const command = enqueueCommand(store, session, 'et.read_range', { address: `A${index}` });
    takeNextCommand(store, session);
    submitReceipt(store, command, { ok: true, result: { blob: 'x'.repeat(400) } });
    finished.push(command);
  }
  // 虚拟时钟：四条结果按完成时间严格递增，淘汰顺序才可判定（同一毫秒完成的命令顺序不稳定）。
  const base = Date.now() - 10_000;
  finished.forEach((command, index) => { command.completedAt = new Date(base + index * 1000).toISOString(); });
  const inFlight = enqueueCommand(store, session, 'et.write_range', {});
  takeNextCommand(store, session);
  const queued = enqueueCommand(store, session, 'et.read_range', {});
  const lockedSession = registerSession(store, { sessionId: 'locked-session', host: 'et', documentKey: 'locked-document' });
  const locked = enqueueCommand(store, lockedSession, 'et.write_range', {});
  takeNextCommand(store, lockedSession);
  await assert.rejects(waitForCommand(locked, 5), { code: 'COMMAND_TIMEOUT' });

  await withConfig({ maxRetainedCommands: 2 }, () => { pruneCommands(store); });
  assert.equal(store.commands.has(finished[0].commandId), false);
  assert.equal(store.commands.has(finished[1].commandId), false);
  assert.equal(store.commands.has(finished[2].commandId), true);
  assert.equal(store.commands.has(inFlight.commandId), true);
  assert.equal(store.commands.has(locked.commandId), true);
  assert.equal(store.commands.has(queued.commandId), true);

  await withConfig({ maxRetainedCommandBytes: 100 }, () => { pruneCommands(store); });
  assert.equal(store.commands.has(finished[2].commandId), false);
  assert.equal(store.commands.has(finished[3].commandId), false);
  assert.equal(store.commands.has(inFlight.commandId), true);
  assert.equal(store.commands.has(locked.commandId), true);

  finished[3].completedAt = new Date(Date.now() - config.commandResultTtlMs - 1000).toISOString();
  store.commands.set(finished[3].commandId, finished[3]);
  await withConfig({ maxRetainedCommandBytes: 8 * 1024 * 1024 }, () => { pruneCommands(store); });
  assert.equal(store.commands.has(finished[3].commandId), false);
});

test('an evicted result leaves a tombstone so the same request id is not silently replayed', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const command = enqueueIdempotent(store, session, 'et.write_range', { address: 'A1', requestId: 'req-evict' });
  takeNextCommand(store, session);
  submitReceipt(store, command, { ok: true, result: { rows: 1 } });
  await withConfig({ maxRetainedCommands: 0 }, () => { pruneCommands(store); });
  assert.equal(store.commands.has(command.commandId), false);
  assert.throws(
    () => enqueueIdempotent(store, session, 'et.write_range', { address: 'A1', requestId: 'req-evict' }),
    (error) => error.code === 'IDEMPOTENCY_RESULT_EVICTED' && error.status === 409,
  );
  assert.equal(store.commands.size, 0);

  // 去重记录本身过期之后，键才重新可用。
  await withConfig({ dedupeRecordTtlMs: 1 }, async () => {
    await new Promise((resolve) => setTimeout(resolve, 5));
    pruneCommands(store);
    const fresh = enqueueIdempotent(store, session, 'et.write_range', { address: 'A1', requestId: 'req-evict' });
    assert.notEqual(fresh.commandId, command.commandId);
  });
});

test('dedupe records are bounded by count and bytes', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  for (let index = 0; index < 5; index += 1) {
    const command = enqueueIdempotent(store, session, 'et.read_range', { address: `A${index}`, requestId: `req-${index}` });
    takeNextCommand(store, session);
    submitReceipt(store, command, { ok: true, result: {} });
  }
  assert.equal(store.dedupe.size, 5);
  await withConfig({ maxDedupeRecords: 2 }, () => { pruneCommands(store); });
  assert.equal(store.dedupe.size, 2);
  await withConfig({ maxDedupeRecordBytes: 1 }, () => { pruneCommands(store); });
  assert.equal(store.dedupe.size, 0);
});
