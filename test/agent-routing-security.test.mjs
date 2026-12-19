// Synthetic in-memory sessions only: no real add-in, document, or binding file.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createStore, registerSession, takeNextCommand, completeCommand } from '../sessionStore.js';
import { saveAgentThread } from '../bindingStore.js';
import { dispatchToAgentSession, selectSession } from '../toolRunner.js';

function fixture() {
  const store = createStore();
  store.bindings = { bindings: [] };
  store.agentProviderState = { threads: {} };
  const add = (id, thread, host = 'et') => {
    const s = registerSession(store, { sessionId: id, host, documentKey: `/synthetic/${id}`, documentName: id, commandProtocol: 'execution-id-v1' });
    s.binding = { threadId: thread, projectId: 'shared', projectPath: '/shared', bindingId: id };
    if (thread) saveAgentThread(store, s, 'deepseek', { threadId: thread, projectId: 'shared' });
    return s;
  };
  return { store, add };
}
async function success(store, session, tool, input, thread) {
  const pending = dispatchToAgentSession(store, tool, input, {threadId: thread, projectId: 'shared'});
  const next = takeNextCommand(store, session).command;
  assert.ok(next);
  completeCommand(store, store.commands.get(next.commandId), {
    sessionId: session.sessionId, documentKey: next.input.__wpsConnectorTarget.documentKey,
    executionId: next.executionId, toolName: next.toolName,
    ok: true, result: { input: next.input },
  });
  return pending;
}
const denied = (fn, code) => assert.rejects(fn, (e) => e.code === code);

test('explicit target cannot use project fallback, nested binding or spoofed identity', async () => {
  const { store, add } = fixture();
  const own = add('own', 'T1');
  add('other', 'T2');
  for (const input of [
    { sessionId: 'other' },
    { sessionId: 'other', threadId: 'T2', projectId: 'shared' },
    { sessionId: 'other', binding: { threadId: 'T2', projectPath: '/shared' }, bindingId: 'other' },
    { sessionId: 'other', conversationId: 'T2', documentKey: '/synthetic/other' },
  ]) await denied(() => dispatchToAgentSession(store, 'et.write_range', input, {threadId:'T1', projectId:'shared'}), 'DEEPSEEK_BOUND_SESSION_NOT_FOUND');
  assert.equal(store.commands.size, 0);
  // The legacy selector retains its original compatibility behavior.
  assert.equal(selectSession(store, { sessionId: 'other', threadId: 'T1', projectId: 'shared' }, 'et').sessionId, 'other');
  assert.ok(own);
});

test('only trusted thread selects, and model routing fields never reach add-in', async () => {
  const { store, add } = fixture();
  const s = add('own', 'T1');
  add('other', 'T2');
  const input = { sessionId: 'own', address: 'A1', threadId: 'T2', conversationId: 'T2', projectName: 'x', projectPath: '/shared', projectId: 'shared', bindingId: 'other', documentKey: '/synthetic/other', documentName: 'other', documentIdentity: {}, documentRole: 'x', binding: { threadId: 'T2' }, host: 'word', agentProvider: 'codex', threadTitle: 'x', threadCwd: '/x' };
  const result = await success(store, s, 'et.read_range', input, 'T1');
  const { __wpsConnectorTarget: target, operationScope, ...clean } = result.input;
  assert.deepEqual(clean, { sessionId: 'own', address: 'A1', threadId: 'T1' });
  assert.equal(target.sessionId, 'own');
  assert.deepEqual(operationScope, { mode: 'document' });
});

test('missing trusted identity, unbound session, offline and wrong host fail closed', async () => {
  const { store, add } = fixture();
  add('own', 'T1');
  add('unbound', '');
  const stale = add('offline', 'T1');
  stale.lastSeenAt = new Date(Date.now() - 60000).toISOString();
  add('word', 'T1', 'word');
  for (const id of [undefined, '', '   ', 42]) await denied(() => dispatchToAgentSession(store, 'et.read_range', { threadId: 'T1', sessionId: 'own' }, id), 'AGENT_THREAD_BINDING_REQUIRED');
  for (const id of ['unbound', 'word', 'unknown']) await denied(() => dispatchToAgentSession(store, 'et.read_range', { sessionId: id }, {threadId:'T1', projectId:'shared'}), 'DEEPSEEK_BOUND_SESSION_NOT_FOUND');
  await denied(() => dispatchToAgentSession(store, 'et.read_range', { sessionId: 'offline' }, {threadId:'T1', projectId:'shared'}), 'SESSION_OFFLINE');
  assert.equal(store.commands.size, 0);
});

test('multiple matches demand session; selection works for four hosts', async () => {
  const { store, add } = fixture();
  const a = add('a', 'T1'); add('b', 'T1');
  await denied(() => dispatchToAgentSession(store, 'et.read_range', {}, {threadId:'T1', projectId:'shared'}), 'AMBIGUOUS_SESSION');
  assert.equal((await success(store, a, 'et.read_range', { sessionId: 'a' }, 'T1')).sessionId, 'a');
  for (const host of ['wpp', 'word', 'excel']) {
    const s = add(host, 'T1', host);
    assert.equal((await success(store, s, `${host}.read_selection`, {}, 'T1')).sessionId, host);
  }
});

test('same thread in another project and legacy records do not authorize', async () => {
  const { store, add } = fixture();
  const s = add('s', 'T1');
  await denied(() => dispatchToAgentSession(store, 'et.read_range', { sessionId: 's' }, {threadId:'T1', projectId:'other-project'}), 'DEEPSEEK_BOUND_SESSION_NOT_FOUND');
  saveAgentThread(store, s, 'deepseek', { threadId:'T1', projectId:'' });
  await denied(() => dispatchToAgentSession(store, 'et.read_range', { sessionId: 's' }, {threadId:'T1', projectId:'shared'}), 'DEEPSEEK_BOUND_SESSION_NOT_FOUND');
  assert.equal(store.commands.size, 0);
});

test('binding in another provider or project alone does not authorize', async () => {
  const { store, add } = fixture();
  const s = add('s', '');
  s.binding = { threadId: 'T1', projectId: 'shared' };
  saveAgentThread(store, s, 'codex', { threadId: 'T1' });
  await denied(() => dispatchToAgentSession(store, 'et.read_range', { sessionId: 's', projectId: 'shared' }, {threadId:'T1', projectId:'shared'}), 'DEEPSEEK_BOUND_SESSION_NOT_FOUND');
});

test('old command protocol is refused before enqueue', async () => {
  const { store, add } = fixture();
  const session = add('legacy', 'T1');
  session.commandProtocol = '';
  await denied(() => dispatchToAgentSession(store, 'et.read_range', { sessionId: 'legacy' }, { threadId: 'T1', projectId: 'shared' }), 'COMMAND_PROTOCOL_UNSUPPORTED');
  assert.equal(store.commands.size, 0);
});
