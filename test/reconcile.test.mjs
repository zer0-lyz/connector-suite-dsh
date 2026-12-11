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
