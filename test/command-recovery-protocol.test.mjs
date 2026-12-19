import test from 'node:test';
import assert from 'node:assert/strict';
import {
  createStore, registerSession, heartbeatSession, reconcileSessions,
  enqueueCommand, takeNextCommand, waitForCommand,
} from '../sessionStore.js';

const protocol = 'execution-id-v1';
const info = { sessionId: 'session', host: 'et', documentKey: 'fixture', documentName: 'fixture' };

test('旧加载项在入队前被明确拒绝，不产生派发或写锁', () => {
  const store = createStore();
  const session = registerSession(store, info);
  assert.throws(() => enqueueCommand(store, session, 'et.read_range'), (error) => {
    assert.equal(error.code, 'COMMAND_PROTOCOL_UNSUPPORTED');
    assert.match(error.message, /刷新/);
    assert.equal(error.details.dispatched, false);
    return true;
  });
  assert.equal(store.commands.size, 0);
  assert.equal(session.queue.length, 0);
  assert.equal(takeNextCommand(store, session).command, null);
});

test('已声明协议的加载项正常派发并带执行实例', () => {
  const store = createStore();
  const session = registerSession(store, { ...info, commandProtocol: protocol });
  const queued = enqueueCommand(store, session, 'et.read_range');
  const { command } = takeNextCommand(store, session);
  assert.equal(command.commandId, queued.commandId);
  assert.ok(command.executionId);
});

test('队列中协议降级时取消等待中的命令，绝不派发', async () => {
  const store = createStore();
  const session = registerSession(store, { ...info, commandProtocol: protocol });
  const command = enqueueCommand(store, session, 'et.read_range');
  const waiting = waitForCommand(command, 1000);
  heartbeatSession(store, session, {});
  assert.equal(takeNextCommand(store, session).command, null);
  await assert.rejects(waiting, (error) => error.code === 'COMMAND_PROTOCOL_UNSUPPORTED');
  assert.equal(command.status, 'cancelled');
  assert.equal(session.inFlightCommandId, '');
});

test('文档清单登记与刷新均按顶层协议协商', () => {
  const store = createStore();
  const body = { host: 'et', clientId: 'client', commandProtocol: protocol, documents: [{ ...info }] };
  reconcileSessions(store, body);
  const session = store.sessions.get('session');
  assert.equal(session.commandProtocol, protocol);
  reconcileSessions(store, { ...body, commandProtocol: undefined });
  assert.throws(() => enqueueCommand(store, session, 'et.read_range'), (error) => error.code === 'COMMAND_PROTOCOL_UNSUPPORTED');
});
