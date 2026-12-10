import test from 'node:test';
import assert from 'node:assert/strict';
import { readDeepseekCatalog } from './deepseekCatalog.js';
import { handleConnectorFetch } from './routes.js';
import { inject } from './index.js';

const ctx = {
  workspaceRegistry: {
    archivedSessionIds: ['archived'],
    list: () => [
      { id: 'w1', title: 'Alpha', path: '/a', sessionIds: ['s1', 'archived', 'blank', 'child', 'missing'] },
      { id: 'w2', title: 'Alpha', path: '/b', sessionIds: ['s2'] },
    ],
  },
  sessionController: { list: async (request, signal) => {
    assert.deepEqual(request, {}); assert.ok(signal instanceof AbortSignal);
    return { items: [
      { sessionId: 's1', blank: false, updatedAt: 9, projections: { values: { title: 'First' } } },
      { sessionId: 's2', blank: false, cwd: '/unrelated', updatedAt: 8 },
      { sessionId: 'archived', blank: false }, { sessionId: 'blank', blank: true },
      { sessionId: 'child', blank: false, origin: 'subagent' },
      { sessionId: 'unassigned', blank: false, cwd: '/a' },
    ] };
  } },
};

test('declares both DSH Host services for Cordis access', () => {
  assert.ok(inject.includes('workspaceRegistry'));
  assert.ok(inject.includes('sessionController'));
});

test('maps workspace membership and filters archived, child and blank sessions', async () => {
  const result = await readDeepseekCatalog(ctx);
  assert.deepEqual(result.projects.map(p => p.projectId), ['w1', 'w2']);
  assert.deepEqual(result.threads.map(t => [t.threadId, t.projectId, t.title]), [['s1', 'w1', 'First'], ['s2', 'w2', 's2']]);
  assert.equal(result.threads[1].projectPath, '/b');
});

test('missing services fail rather than masquerade as empty catalog', async () => {
  await assert.rejects(readDeepseekCatalog({}), error => error.code === 'DEEPSEEK_CATALOG_UNAVAILABLE');
});

test('authenticated agent catalog route uses host context', async () => {
  const handshake = await handleConnectorFetch(new Request('http://127.0.0.1/api/handshake'));
  const { token } = await handshake.json();
  const response = await handleConnectorFetch(new Request('http://127.0.0.1/api/agent/catalog?provider=deepseek', { headers: { 'x-connector-token': token } }), { dshContext: ctx });
  assert.equal(response.status, 200);
  const result = await response.json();
  assert.equal(result.provider, 'deepseek'); assert.equal(result.threads.length, 2);
  const unavailable = await handleConnectorFetch(new Request('http://127.0.0.1/api/agent/catalog?provider=deepseek', { headers: { 'x-connector-token': token } }));
  assert.equal(unavailable.status, 503);
});
