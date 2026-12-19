import test from 'node:test';
import assert from 'node:assert/strict';
import { createStore, reconcileSessions, registerSession, takeNextCommand } from '../sessionStore.js';

test('empty command polling cannot revive a stale session', () => {
  const store = createStore();
  const session = registerSession(store, { sessionId: 'stale', host: 'et', documentKey: 'stale' });
  session.status = 'offline';
  session.lastSeenAt = '2020-01-01T00:00:00.000Z';
  assert.equal(takeNextCommand(store, session).command, null);
  assert.equal(session.status, 'offline');
  assert.equal(session.lastSeenAt, '2020-01-01T00:00:00.000Z');
  assert.equal(session.commandPollSeen, true);
});

function add(store, sessionId, host, clientId, documentKey = sessionId) {
  return registerSession(store, { sessionId, host, clientId, documentKey });
}

test('reconcile only removes stale sessions for the same host and client', () => {
  const store = createStore();
  add(store, 'live', 'et', 'a');
  add(store, 'stale', 'et', 'a');
  add(store, 'legacy', 'et', '');
  add(store, 'other-client', 'et', 'b');
  add(store, 'other-host', 'wpp', 'a');
  const result = reconcileSessions(store, { host: 'et', clientId: 'a', documents: [{ sessionId: 'live', documentKey: 'live' }] });
  assert.deepEqual(result.removed, ['stale']);
  assert.deepEqual([...store.sessions.keys()], ['live', 'legacy', 'other-client', 'other-host']);
});

test('legacy client refreshes own session but never sweeps unidentified sessions', () => {
  const store = createStore();
  const live = add(store, 'live', 'et', '');
  live.commandPollSeen = true;
  add(store, 'unidentified', 'et', '');
  add(store, 'modern', 'et', 'a');
  const result = reconcileSessions(store, { host: 'et', documents: [{ sessionId: 'live', documentKey: 'live' }] });
  assert.deepEqual(result.removed, []);
  assert.equal(store.sessions.get('live'), live);
  assert.equal(live.commandPollSeen, true);
  assert.equal(store.sessions.size, 3);
});

test('collisions do not overwrite other hosts or clients and suppress cleanup', () => {
  for (const [host, clientId] of [['et', 'b'], ['wpp', 'a'], ['et', '']]) {
    const store = createStore();
    const foreign = add(store, 'collision', host, clientId, 'old-key');
    add(store, 'stale', 'et', 'a');
    const result = reconcileSessions(store, { host: 'et', clientId: 'a', documents: [{ sessionId: 'collision', documentKey: 'new-key' }] });
    assert.deepEqual(result.removed, []);
    assert.equal(store.sessions.get('collision'), foreign);
    assert.equal(foreign.documentKey, 'old-key');
    assert.ok(store.sessions.has('stale'));
  }
});

test('new registration does not deduplicate another client with the same document', () => {
  const store = createStore();
  const foreign = add(store, 'foreign', 'et', 'b', 'shared');
  const result = reconcileSessions(store, { host: 'et', clientId: 'a', documents: [{ sessionId: 'mine', documentKey: 'shared' }] });
  assert.equal(result.sessions.length, 1);
  assert.equal(store.sessions.get('foreign'), foreign);
  assert.equal(store.sessions.get('mine').clientId, 'a');
});

test('missing or malformed scope and partial lists never clear sessions', () => {
  for (const body of [
    { clientId: 'a', documents: [] },
    { host: 'et', clientId: 'a' },
    { host: 'et', clientId: 'a', documents: [null] },
    { host: 'et', clientId: 'a', documents: [{ documentKey: '' }] },
    { host: 'et', clientId: 'a', documents: [{ documentKey: 'x', sessionId: 'id' }, { documentKey: 'y', sessionId: 'id' }] },
  ]) {
    const store = createStore();
    add(store, 'stale', 'et', 'a');
    assert.deepEqual(reconcileSessions(store, body).removed, []);
    assert.ok(store.sessions.has('stale'));
  }
});

test('empty valid list removes only the exact owned scope', () => {
  const store = createStore();
  add(store, 'mine', 'et', 'a');
  add(store, 'foreign', 'wpp', 'a');
  assert.deepEqual(reconcileSessions(store, { host: 'et', clientId: 'a', documents: [] }).removed, ['mine']);
  assert.ok(store.sessions.has('foreign'));
});


test('reconcile carries binding and DeepSeek thread when a document is saved under a new name', () => {
  const store = createStore();
  store.bindings = { bindings: [] };
  store.agentProviderState = { version: 1, threads: {} };
  const oldIdentity = { name: 'old.xlsx', fullPath: '/tmp/old.xlsx', runtimeKey: 'runtime-abc' };
  registerSession(store, { sessionId: 'et-old', host: 'et', clientId: 'a', documentKey: '/tmp/old.xlsx', documentName: 'old.xlsx', documentIdentity: oldIdentity });
  store.bindings.bindings.push({ bindingId: 'b1', host: 'et', documentKey: '/tmp/old.xlsx', documentName: 'old.xlsx', documentIdentity: oldIdentity, threadId: 't1' });
  const oldStateKey = `deepseek:v2::${JSON.stringify(['et', '/tmp/old.xlsx'])}`;
  store.agentProviderState.threads[oldStateKey] = { host: 'et', documentKey: '/tmp/old.xlsx', sessionId: 'et-old', projectId: 'p1', threadId: 't1' };
  const newIdentity = { name: 'new.xlsx', fullPath: '/tmp/new.xlsx', runtimeKey: 'runtime-abc' };
  const result = reconcileSessions(store, { host: 'et', clientId: 'a', documents: [{ sessionId: 'et-new', documentKey: '/tmp/new.xlsx', documentName: 'new.xlsx', documentIdentity: newIdentity }] });
  assert.equal(result.carriedBindings.length, 1);
  const moved = result.carriedBindings[0];
  assert.equal(moved.fromSessionId, 'et-old');
  assert.equal(moved.toSessionId, 'et-new');
  assert.equal(moved.carriedBinding, true);
  assert.equal(moved.carriedAgentThread, true);
  assert.equal(store.bindings.bindings.length, 1);
  assert.equal(store.bindings.bindings[0].bindingId, 'b1');
  assert.equal(store.bindings.bindings[0].documentKey, '/tmp/new.xlsx');
  assert.equal(store.bindings.bindings[0].documentName, 'new.xlsx');
  const newStateKey = `deepseek:v2::${JSON.stringify(['et', '/tmp/new.xlsx'])}`;
  assert.equal(store.agentProviderState.threads[oldStateKey], undefined);
  assert.equal(store.agentProviderState.threads[newStateKey].threadId, 't1');
  assert.equal(store.agentProviderState.threads[newStateKey].sessionId, 'et-new');
  assert.equal(store.agentProviderState.threads[newStateKey].projectId, 'p1');
  assert.equal(store.sessions.has('et-old'), false);
  assert.equal(store.sessions.get('et-new').binding.bindingId, 'b1');
  assert.equal(result.sessions[0].binding.bindingId, 'b1');
});

test('reconcile does not carry a binding when runtimeKey differs (two different documents)', () => {
  const store = createStore();
  store.bindings = { bindings: [] };
  store.agentProviderState = { version: 1, threads: {} };
  registerSession(store, { sessionId: 'et-old', host: 'et', clientId: 'a', documentKey: '/tmp/old.xlsx', documentName: 'old.xlsx', documentIdentity: { fullPath: '/tmp/old.xlsx', runtimeKey: 'runtime-abc' } });
  store.bindings.bindings.push({ bindingId: 'b1', host: 'et', documentKey: '/tmp/old.xlsx', documentIdentity: { fullPath: '/tmp/old.xlsx', runtimeKey: 'runtime-abc' } });
  const result = reconcileSessions(store, { host: 'et', clientId: 'a', documents: [{ sessionId: 'et-new', documentKey: '/tmp/new.xlsx', documentName: 'new.xlsx', documentIdentity: { fullPath: '/tmp/new.xlsx', runtimeKey: 'runtime-xyz' } }] });
  assert.equal(result.carriedBindings.length, 0);
  assert.equal(store.bindings.bindings[0].documentKey, '/tmp/old.xlsx');
  assert.deepEqual(result.removed, ['et-old']);
});
