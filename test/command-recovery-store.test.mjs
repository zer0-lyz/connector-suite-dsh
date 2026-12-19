import test from 'node:test';
import assert from 'node:assert/strict';
import { createStore, registerSession as registerRawSession, heartbeatSession, enqueueCommand, takeNextCommand, waitForCommand, submitReceipt, reconcileLateReceipt, heartbeatCommand, commandHoldsWriteLock, reconcileSessions, pruneOfflineSessions } from '../sessionStore.js';

const registerSession = (store, body, options) => registerRawSession(store, { commandProtocol: 'execution-id-v1', ...body }, options);

async function setup() {
  const store = createStore();
  const session = registerSession(store, { sessionId: 's1', host: 'et', documentKey: 'doc', clientId: 'client' });
  const command = enqueueCommand(store, session, 'et.write_range', { requestId: 'r1', value: 1 }, { authScope: 'scope' });
  const dispatched = takeNextCommand(store, session).command;
  await assert.rejects(waitForCommand(command, 5), { code: 'COMMAND_TIMEOUT' });
  return { store, session, command, dispatched };
}

test('execution heartbeats extend the deadline; a stopped heartbeat becomes unknown', async () => {
  const store = createStore();
  const session = registerSession(store, { sessionId: 'lease', host: 'et', documentKey: 'doc' });
  const command = enqueueCommand(store, session, 'et.read_range', {});
  const dispatched = takeNextCommand(store, session).command;
  const identity = { sessionId: 'lease', documentKey: 'doc', executionId: dispatched.executionId };
  const waiting = waitForCommand(command, 40);
  const timer = setInterval(() => heartbeatCommand(store, command, identity), 8);
  await new Promise((resolve) => setTimeout(resolve, 100));
  assert.equal(command.status, 'dispatched');
  clearInterval(timer);
  await assert.rejects(waiting, { code: 'COMMAND_TIMEOUT' });
  assert.equal(command.status, 'unknown');
});

test('matching heartbeat and late terminal receipt reconcile automatically', async () => {
  const { store, command, dispatched } = await setup();
  const identity = { sessionId: 's1', documentKey: 'doc', executionId: dispatched.executionId };
  heartbeatCommand(store, command, identity);
  const result = submitReceipt(store, command, { ...identity, ok: true, result: { wrote: true } });
  assert.equal(result.autoReconciled, true);
  assert.equal(commandHoldsWriteLock(command), false);
  assert.deepEqual(await waitForCommand(command), { wrote: true });
});

test('long-running execution with a fresh heartbeat retains its session', () => {
  const store = createStore();
  const session = registerSession(store, { sessionId: 'lease-long', host: 'et', documentKey: 'doc' });
  const command = enqueueCommand(store, session, 'et.read_range', {});
  const dispatched = takeNextCommand(store, session).command;
  command.deliveredAt = new Date(Date.now() - 600000).toISOString();
  session.lastSeenAt = new Date(Date.now() - 600000).toISOString();
  heartbeatCommand(store, command, { sessionId: 'lease-long', documentKey: 'doc', executionId: dispatched.executionId });
  pruneOfflineSessions(store);
  assert.equal(store.sessions.get('lease-long'), session);
  assert.equal(session.status, 'online');
});

test('unknown blocks new work across registration but idempotent retry returns same command', async () => {
  const { store, session, command } = await setup();
  assert.equal(enqueueCommand(store, session, 'et.write_range', { requestId: 'r1', value: 1 }, { authScope: 'scope' }), command);
  assert.throws(() => enqueueCommand(store, session, 'et.write_range', { value: 2 }), { code: 'COMMAND_OUTCOME_UNKNOWN' });
  const other = registerSession(store, { sessionId: 's2', host: 'et', documentKey: 'doc' });
  assert.equal(takeNextCommand(store, other).busy, true);
  reconcileSessions(store, { host: 'et', clientId: 'client', documents: [] });
  assert.equal(store.sessions.has('s1'), true);
  assert.equal(commandHoldsWriteLock(command), true);
});

test('heartbeat is bound to execution identity and cannot release unknown', async () => {
  const { store, command, dispatched } = await setup();
  const identity = { sessionId: 's1', documentKey: 'doc', executionId: dispatched.executionId };
  assert.equal(heartbeatCommand(store, command, identity).status, 'unknown');
  assert.throws(() => heartbeatCommand(store, command, { ...identity, executionId: 'wrong' }), { code: 'COMMAND_HEARTBEAT_IDENTITY_MISMATCH' });
  assert.throws(() => reconcileLateReceipt(store, command, { decision: 'abandon', reason: 'offline' }), { code: 'RECONCILE_UNSAFE_ABANDON' });
  assert.equal(commandHoldsWriteLock(command), true);
});

test('fully identified late receipt automatically reconciles without heartbeat, with duplicate replay safe', async () => {
  const { store, command, dispatched } = await setup();
  const receipt = { sessionId: 's1', documentKey: 'doc', executionId: dispatched.executionId, ok: true, result: { wrote: true } };
  assert.equal(command.lastHeartbeatAt, undefined);
  const result = submitReceipt(store, command, receipt);
  assert.equal(result.late, true);
  assert.equal(result.autoReconciled, true);
  assert.equal(submitReceipt(store, command, receipt).duplicate, true);
  assert.equal(commandHoldsWriteLock(command), false);
  assert.equal(command.status, 'unknown');
  assert.equal(reconcileLateReceipt(store, command, { decision: 'accept' }).duplicate, true);
  assert.deepEqual(await waitForCommand(command), { wrote: true });
});

test('mismatched late execution, session, or document cannot reconcile or poison receipt ledger', async () => {
  const { store, command, dispatched } = await setup();
  const receipt = { sessionId: 's1', documentKey: 'doc', executionId: dispatched.executionId, ok: true };
  for (const [changed, code] of [
    [{ sessionId: 'other' }, 'COMMAND_SESSION_MISMATCH'],
    [{ documentKey: 'other' }, 'COMMAND_DOCUMENT_MISMATCH'],
    [{ executionId: 'other' }, 'COMMAND_EXECUTION_MISMATCH'],
    [{ executionId: '' }, 'COMMAND_RECEIPT_IDENTITY_REQUIRED'],
  ]) {
    assert.throws(() => submitReceipt(store, command, { ...receipt, ...changed }), { code });
    assert.equal(commandHoldsWriteLock(command), true);
    assert.equal(command.receipt, undefined);
  }
  assert.equal(submitReceipt(store, command, receipt).autoReconciled, true);
  assert.equal(commandHoldsWriteLock(command), false);
});

test('unidentified late receipt stays locked', async () => {
  const { store, command, dispatched } = await setup();
  assert.throws(() => submitReceipt(store, command, { ok: true, result: {} }), { code: 'COMMAND_RECEIPT_IDENTITY_REQUIRED' });
  assert.throws(() => reconcileLateReceipt(store, command, { decision: 'accept' }), { code: 'RECONCILE_RECEIPT_NOT_FOUND' });
  assert.equal(commandHoldsWriteLock(command), true);
  submitReceipt(store, command, { sessionId: 's1', documentKey: 'doc', executionId: dispatched.executionId, ok: true });
  assert.equal(reconcileLateReceipt(store, command, { decision: 'accept' }).writeLockReleased, true);
});

test('manual abandon requires explicit stopped confirmation and preserves unknown outcome', async () => {
  const { store, session, command } = await setup();
  assert.throws(() => reconcileLateReceipt(store, command, { decision: 'abandon', reason: 'offline' }), { code: 'RECONCILE_UNSAFE_ABANDON' });
  const result = reconcileLateReceipt(store, command, { decision: 'abandon', reason: '人工核实原执行进程已结束', confirmedStopped: true });
  assert.equal(result.writeLockReleased, true);
  assert.equal(command.status, 'unknown');
  const next = enqueueCommand(store, session, 'et.read_range', {});
  assert.equal(takeNextCommand(store, session).command.commandId, next.commandId);
});

test('idempotency survives session replacement and detects tool changes', async () => {
  const { store, command } = await setup();
  const replacement = registerSession(store, { sessionId: 's2', host: 'et', documentKey: 'doc' });
  assert.equal(enqueueCommand(store, replacement, 'et.write_range', { requestId: 'r1', value: 1 }, { authScope: 'scope' }), command);
  assert.throws(() => enqueueCommand(store, replacement, 'et.clear_range', { requestId: 'r1', value: 1 }, { authScope: 'scope' }), { code: 'IDEMPOTENCY_CONFLICT' });
});

test('idempotency ignores changed session selector for the same document', () => {
  const store = createStore();
  const first = registerSession(store, { sessionId: 'old', host: 'et', documentKey: 'doc' });
  const command = enqueueCommand(store, first, 'et.write_range', { requestId: 'same', sessionId: 'old', value: 1 }, { authScope: 'scope' });
  const next = registerSession(store, { sessionId: 'new', host: 'et', documentKey: 'doc' });
  assert.equal(enqueueCommand(store, next, 'et.write_range', { requestId: 'same', sessionId: 'new', value: 1 }, { authScope: 'scope' }), command);
});

test('same session cannot switch host or document while execution is unresolved', async () => {
  const { store, session, command } = await setup();
  assert.throws(() => registerSession(store, { sessionId: 's1', host: 'et', documentKey: 'other' }), { code: 'SESSION_IDENTITY_LOCKED' });
  assert.throws(() => heartbeatSession(store, session, { documentIdentity: { fullPath: 'other' } }), { code: 'SESSION_IDENTITY_LOCKED' });
  assert.throws(() => heartbeatSession(store, session, { host: 'wpp' }), { code: 'SESSION_IDENTITY_LOCKED' });
  assert.equal(commandHoldsWriteLock(command), true);
  assert.equal(store.sessions.get('s1').documentKey, 'doc');
});
