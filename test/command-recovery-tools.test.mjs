import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createStore, registerSession, enqueueCommand, takeNextCommand, waitForCommand } from '../sessionStore.js';
import { saveAgentThread } from '../bindingStore.js';
import { agentCommands, reconcileAgentCommand, dispatchToAgentSession } from '../toolRunner.js';
import { buildCommandChannel } from '../statusTool.js';

function fixture() {
  const store = createStore();
  store.bindings = { bindings: [] };
  store.agentProviderState = { threads: {} };
  const session = registerSession(store, { sessionId: 's', host: 'et', documentKey: '/synthetic/document', documentName: 'mock', commandProtocol: 'execution-id-v1' });
  saveAgentThread(store, session, 'deepseek', { threadId: 't', projectId: 'p' });
  return { store, session, identity: { threadId: 't', projectId: 'p' } };
}

test('reconciliation requires exact agent scope, confirmation and target identity', () => {
  const { store, session, identity } = fixture();
  const cmd = enqueueCommand(store, session, 'et.write_range', {}, { authScope: 'agent:t' });
  cmd.status = 'unknown';
  cmd.lateReceipts.push({ digest: 'd', ok: true, result: {} });
  assert.equal(agentCommands(store, identity).length, 1);
  assert.equal(agentCommands(store, { threadId: 'other', projectId: 'p' }).length, 0);
  assert.throws(() => reconcileAgentCommand(store, identity, { commandId: cmd.commandId, decision: 'accept', digest: 'd' }), { code: 'INVALID_ARGUMENT' });
  assert.throws(() => reconcileAgentCommand(store, identity, { commandId: cmd.commandId, decision: 'accept', confirmed: true }), { code: 'INVALID_ARGUMENT' });
  assert.throws(() => reconcileAgentCommand(store, { threadId: 'other', projectId: 'p' }, { commandId: cmd.commandId, decision: 'accept', digest: 'd', confirmed: true }), { code: 'COMMAND_NOT_FOUND' });
  cmd.target.documentKey = '';
  assert.throws(() => reconcileAgentCommand(store, identity, { commandId: cmd.commandId, decision: 'accept', digest: 'd', confirmed: true }), { code: 'RECONCILE_SESSION_MISMATCH' });
  assert.equal(cmd.reconciled, undefined);
});

test('offline bound session differs from an unbound session', async () => {
  const { store, session, identity } = fixture();
  session.lastSeenAt = new Date(Date.now() - 60000).toISOString();
  await assert.rejects(() => dispatchToAgentSession(store, 'et.read_range', { sessionId: 's' }, identity), { code: 'SESSION_OFFLINE' });
  await assert.rejects(() => dispatchToAgentSession(store, 'et.read_range', { sessionId: 'other' }, identity), { code: 'DEEPSEEK_BOUND_SESSION_NOT_FOUND' });
});

test('status exposes only this conversation pump and blocked command', async () => {
  const { store, session, identity } = fixture();
  const command = enqueueCommand(store, session, 'et.write_range', {}, { authScope: 'agent:t' });
  takeNextCommand(store, session);
  await assert.rejects(waitForCommand(command, 5), { code: 'COMMAND_TIMEOUT' });
  const state = buildCommandChannel(store, identity);
  assert.equal(state.unknownCount, 1);
  assert.equal(state.sessions[0].commandPumpStatus.state, 'busy');
  assert.equal(state.sessions[0].inFlight.commandId, command.commandId);
  assert.equal(state.sessions[0].inFlight.status, 'unknown');
  assert.equal(state.sessions[0].timeoutCount, 1);
  assert.equal(buildCommandChannel(store, { threadId: 'other', projectId: 'p' }).unknownCount, 0);
});
