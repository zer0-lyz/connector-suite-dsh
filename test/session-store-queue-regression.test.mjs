import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  createStore, registerSession, enqueueCommand, waitForCommand,
  takeNextCommand, completeCommand, publicSession,
} from '../sessionStore.js';

const registration = { sessionId: 'synthetic-session', host: 'et', documentKey: 'synthetic-document' };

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
  assert.equal(expired.status, 'timed_out');
  assert.equal(cancelled.status, 'cancelled');
  assert.equal(session.queue.length, 0);
});

test('same-id registration preserves delivered and timed-out in-flight exclusion', async () => {
  const store = createStore();
  let session = registerSession(store, registration);
  const first = enqueueCommand(store, session, 'et.write_range', {});
  const wait = waitForCommand(first, 5);
  assert.equal(takeNextCommand(store, session).command.commandId, first.commandId);
  session = registerSession(store, registration);
  const second = enqueueCommand(store, session, 'et.write_range', {});
  assert.equal(publicSession(store, session).commandPump.inFlightCommandId, first.commandId);
  assert.deepEqual(takeNextCommand(store, session), { command: null, busy: true });
  await assert.rejects(wait, { code: 'COMMAND_TIMEOUT' });
  session = registerSession(store, registration);
  assert.deepEqual(takeNextCommand(store, session), { command: null, busy: true });
  completeCommand(store, first, { ok: true, result: { synthetic: true } });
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

test('late result after timeout is recorded against the timed-out command without replay', async () => {
  const store = createStore();
  let session = registerSession(store, registration);
  const command = enqueueCommand(store, session, 'et.write_range', {});
  const wait = waitForCommand(command, 5);
  assert.equal(takeNextCommand(store, session).command.commandId, command.commandId);
  await assert.rejects(wait, (error) => error.code === 'COMMAND_TIMEOUT' && error.details.phase === 'delivered' && error.details.replay === false);
  session = registerSession(store, registration);
  assert.deepEqual(takeNextCommand(store, session), { command: null, busy: true });
  completeCommand(store, command, { ok: true, result: { late: true } });
  assert.equal(command.status, 'completed');
  assert.equal(command.lateResult, true);
  assert.deepEqual(command.result, { late: true });
  session = store.sessions.get(session.sessionId);
  assert.equal(session.queue.length, 0);
  assert.equal(takeNextCommand(store, session).command, null);
  assert.equal(store.commands.get(command.commandId).result.late, true);
});
