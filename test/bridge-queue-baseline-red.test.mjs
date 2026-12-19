// 临时红测：只使用基线就存在的导出，验证 5.3 要求的行为。
// 用途是证明这些行为在基线代码上真实失败（而不是因为缺少新导出而加载失败）。
import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  createStore, registerSession as registerRawSession, enqueueCommand, waitForCommand,
  takeNextCommand, completeCommand, publicSession,
} from '../sessionStore.js';

const registration = { sessionId: 'red-session', host: 'et', documentKey: 'red-document' };
const registerSession = (store, body) => registerRawSession(store, { commandProtocol: 'execution-id-v1', ...body });

test('未领用超时的命令必须作废，且绝不能再被派发', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const command = enqueueCommand(store, session, 'et.write_range', { address: 'A1' });
  await assert.rejects(waitForCommand(command, 5));
  assert.equal(command.status, 'cancelled');
  assert.equal(takeNextCommand(store, session).command, null);
});

test('已派发超时必须落成 unknown 并一直占着写锁', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const command = enqueueCommand(store, session, 'et.write_range', { address: 'A1' });
  const wait = waitForCommand(command, 5);
  takeNextCommand(store, session);
  await assert.rejects(wait, (error) => error.details?.phase === 'dispatched' && error.details?.status === 'unknown');
  assert.equal(command.status, 'unknown');
  assert.throws(() => enqueueCommand(store, session, 'et.write_range', { address: 'B2' }), { code: 'COMMAND_OUTCOME_UNKNOWN' });
  assert.deepEqual(takeNextCommand(store, session), { command: null, busy: true });
  assert.equal(publicSession(store, session).commandPump.inFlightCommandId, command.commandId);
  assert.equal(session.queue.length, 0);
});

test('身份匹配的迟到回执自动对账，不覆盖或重放既有状态', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const command = enqueueCommand(store, session, 'et.write_range', { address: 'A1' });
  const wait = waitForCommand(command, 5);
  takeNextCommand(store, session);
  await assert.rejects(wait);
  completeCommand(store, command, { sessionId: session.sessionId, documentKey: session.documentKey, executionId: command.executionId, ok: true, result: { late: true } });
  assert.equal(command.status, 'unknown');
  assert.equal(command.result, undefined);
  assert.equal(command.reconciled.status, 'completed');
  assert.deepEqual(takeNextCommand(store, session), { command: null });
});

test('同一个稳定请求 ID 只能产生一条命令', async () => {
  const store = createStore();
  const session = registerSession(store, registration);
  const first = enqueueCommand(store, session, 'et.write_range', { address: 'A1', requestId: 'req-1' }, { authScope: 'binding:red' });
  const second = enqueueCommand(store, session, 'et.write_range', { address: 'A1', requestId: 'req-1' }, { authScope: 'binding:red' });
  assert.equal(second.commandId, first.commandId);
  assert.equal(store.commands.size, 1);
  assert.equal(session.queue.length, 1);
  assert.equal(Object.hasOwn(first.input, 'requestId'), false);
});
