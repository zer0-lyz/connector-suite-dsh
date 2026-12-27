import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, symlink, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readDeepseekCatalog, resolveThreadIdentity } from './deepseekCatalog.js';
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

test('thread identity relies on workspace ownership even when list() filters the current session', async () => {
  const filteredCtx = {
    ...ctx,
    sessionController: { list: async () => ({ items: [{ sessionId: 'some-other-session', projections: { values: { title: 'Other' } } }] }) },
  };
  const identity = await resolveThreadIdentity(filteredCtx, 's1');
  assert.equal(identity.threadId, 's1');
  assert.equal(identity.projectId, 'w1');
  assert.equal(identity.projectName, 'Alpha');
  assert.equal(identity.projectPath, '/a');
  assert.equal(identity.threadTitle, 's1');
});

test('thread identity rejects sessions that belong to no workspace or to several', async () => {
  await assert.rejects(resolveThreadIdentity(ctx, 'not-a-member'), error => error.code === 'THREAD_NOT_FOUND' && error.status === 409);
  const ambiguousCtx = {
    ...ctx,
    workspaceRegistry: { list: () => [
      { id: 'w1', title: 'Alpha', path: '/a', sessionIds: ['s1'] },
      { id: 'w2', title: 'Beta', path: '/b', sessionIds: ['s1'] },
    ] },
  };
  await assert.rejects(resolveThreadIdentity(ambiguousCtx, 's1'), error => error.code === 'THREAD_IDENTITY_AMBIGUOUS' && error.status === 409);
});

test('thread identity still resolves when optional title lookup fails', async () => {
  const ctxWithBrokenDirectory = { ...ctx, sessionController: { list: async () => { throw new Error('restricted'); } } };
  const identity = await resolveThreadIdentity(ctxWithBrokenDirectory, 's1');
  assert.equal(identity.projectId, 'w1');
  assert.equal(identity.threadTitle, 's1');
});

test('thread identity falls back to canonical cwd when the workspace path became a symlink', async () => {
  const root = await mkdtemp(join(tmpdir(), 'cs-identity-'));
  try {
    const real = join(root, 'real-workspace');
    const link = join(root, 'linked-workspace');
    await mkdir(real);
    await symlink(real, link, 'dir');
    const symlinkedCtx = {
      workspaceRegistry: {
        archivedSessionIds: [],
        // 宿主的活动名单：登记路径是符号链接时，这个会话被滤掉。
        list: () => [
          { id: 'w-real', title: 'Real', path: link, sessionIds: [] },
          { id: 'w-other', title: 'Other', path: join(root, 'other'), sessionIds: [] },
        ],
      },
      sessionController: { list: async () => ({ items: [{ sessionId: 's-live', cwd: real, projections: { values: { title: 'Live' } } }] }) },
    };
    const identity = await resolveThreadIdentity(symlinkedCtx, 's-live');
    assert.equal(identity.projectId, 'w-real');
    assert.equal(identity.projectPath, link);
    assert.equal(identity.threadTitle, 'Live');
    // 活动名单里已有归属时不走补判：登记路径换成真实路径后仍以名单为准。
    const listedCtx = { ...symlinkedCtx, workspaceRegistry: { archivedSessionIds: [], list: () => [{ id: 'w-real', title: 'Real', path: link, sessionIds: ['s-live'] }] } };
    assert.deepEqual(await resolveThreadIdentity(listedCtx, 's-live'), identity);
    // 目录对不上任何工作区时仍然拒绝。
    await assert.rejects(
      resolveThreadIdentity({ ...symlinkedCtx, sessionController: { list: async () => ({ items: [{ sessionId: 's-live', cwd: join(root, 'elsewhere') }] }) } }, 's-live'),
      error => error.code === 'THREAD_NOT_FOUND' && error.details.sessionListed === true,
    );
  } finally { await rm(root, { recursive: true, force: true }); }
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

test('thread identity resolves the workspace directory through the v3 environments table', async () => {
  // DSH 0.4.0-rc.1: records carry defaultEnvironmentId, Workspace no longer exposes `path`.
  const v3ctx = {
    workspaceRegistry: {
      archivedSessionIds: [],
      environments: { mainDirectory: (id) => (id === 'env-1' ? '/real/default-workspace' : '/real/other') },
      list: () => [
        { id: 'w1', title: 'default-workspace', defaultEnvironmentId: 'env-1', sessionIds: ['s1'] },
        { id: 'w2', title: 'Other', defaultEnvironmentId: 'env-2', sessionIds: [] },
      ],
    },
    sessionController: { list: async () => ({ items: [
      { sessionId: 's1', blank: false, cwd: '/real/default-workspace', projections: { values: { title: 'Office连接器' } } },
    ] }) },
  };
  const identity = await resolveThreadIdentity(v3ctx, 's1');
  assert.equal(identity.projectPath, '/real/default-workspace');
  assert.equal(identity.threadCwd, '/real/default-workspace');
  assert.equal(identity.projectId, 'w1');
  assert.equal(identity.threadTitle, 'Office连接器');
  const catalog = await readDeepseekCatalog(v3ctx);
  assert.equal(catalog.projects[0].projectPath, '/real/default-workspace');
  assert.equal(catalog.threads[0].threadTitle, 'Office连接器');
});

test('thread identity still reads the v2 path field when no environments service exists', async () => {
  const v2ctx = {
    workspaceRegistry: {
      archivedSessionIds: [],
      list: () => [{ id: 'w1', title: 'Alpha', path: '/a', sessionIds: ['s1'] }],
    },
    sessionController: { list: async () => ({ items: [{ sessionId: 's1', blank: false }] }) },
  };
  const identity = await resolveThreadIdentity(v2ctx, 's1');
  assert.equal(identity.projectPath, '/a');
});

test('thread identity refuses a workspace whose directory cannot be resolved', async () => {
  const broken = {
    workspaceRegistry: {
      archivedSessionIds: [],
      environments: { mainDirectory: () => { throw new Error('missing environment'); } },
      list: () => [{ id: 'w1', title: 'Broken', defaultEnvironmentId: 'env-x', sessionIds: ['s1'] }],
    },
    sessionController: { list: async () => ({ items: [{ sessionId: 's1', blank: false }] }) },
  };
  await assert.rejects(() => resolveThreadIdentity(broken, 's1'), (error) => error?.code === 'THREAD_IDENTITY_UNAVAILABLE');
});

// ── 子智能体继承 ────────────────────────────────────────────────────────
// 子智能体的会话号和父对话不同，但文档绑定和命令可见性都记在根对话上。
function lineageContext(sessions, workspaces) {
  return {
    ...ctx,
    sessionController: { list: async () => ({ items: sessions }) },
    workspaceRegistry: { archivedSessionIds: [], list: () => workspaces },
  };
}

const ROOT_WORKSPACE = [{ id: 'w1', title: 'Alpha', sessionIds: ['root', 'child', 'grandchild'], path: '/synthetic/root' }];

test('subagent identity resolves to the root thread and keeps who is acting', async () => {
  const context = lineageContext([
    { sessionId: 'root', blank: false },
    { sessionId: 'child', blank: false, origin: 'subagent', parentSessionId: 'root' },
    { sessionId: 'grandchild', blank: false, origin: 'subagent', parentSessionId: 'child' },
  ], ROOT_WORKSPACE);
  const child = await resolveThreadIdentity(context, 'child');
  assert.equal(child.threadId, 'root', '子智能体用根对话的身份访问绑定');
  assert.equal(child.projectId, 'w1');
  assert.equal(child.actingThreadId, 'child');
  assert.equal(child.rootThreadId, 'root');
  assert.equal(child.parentSessionId, 'root');
  assert.equal(child.delegationDepth, 1);
  assert.equal(child.inherited, true);

  const grandchild = await resolveThreadIdentity(context, 'grandchild');
  assert.equal(grandchild.threadId, 'root', '多层委派一路上溯到根对话');
  assert.equal(grandchild.delegationDepth, 2);
  assert.equal(grandchild.actingThreadId, 'grandchild');

  const root = await resolveThreadIdentity(context, 'root');
  assert.equal(root.threadId, 'root');
  assert.equal(root.inherited, undefined, '根对话身份不带继承标记');
});

test('subagent identity trusts the execution context when the session list omits lineage', async () => {
  const context = lineageContext([
    { sessionId: 'root', blank: false },
    { sessionId: 'child', blank: false },
  ], ROOT_WORKSPACE);
  const hint = { origin: 'subagent', parentSessionId: 'root' };
  const child = await resolveThreadIdentity(context, 'child', undefined, hint);
  assert.equal(child.threadId, 'root');
  assert.equal(child.actingThreadId, 'child');
  assert.equal(child.inherited, true);
});

test('subagent whose root thread is unknown is refused instead of acting as its own thread', async () => {
  const context = lineageContext([
    { sessionId: 'child', blank: false, origin: 'subagent', parentSessionId: 'gone' },
  ], ROOT_WORKSPACE);
  await assert.rejects(() => resolveThreadIdentity(context, 'child'),
    (error) => error.code === 'SUBAGENT_ROOT_THREAD_NOT_FOUND' && error.status === 409);
});

test('a cycle in the lineage chain stops instead of looping', async () => {
  const context = lineageContext([
    { sessionId: 'a', blank: false, origin: 'subagent', parentSessionId: 'b' },
    { sessionId: 'b', blank: false, origin: 'subagent', parentSessionId: 'a' },
  ], [{ id: 'w1', title: 'Alpha', sessionIds: ['a', 'b'], path: '/synthetic/root' }]);
  await assert.rejects(() => resolveThreadIdentity(context, 'a'),
    (error) => error.code === 'SUBAGENT_ROOT_THREAD_NOT_FOUND');
});

test('catalog lists subagent sessions under their root thread', async () => {
  const context = lineageContext([
    { sessionId: 'root', blank: false, projections: { values: { title: '主对话' } } },
    { sessionId: 'child', blank: false, origin: 'subagent', parentSessionId: 'root', title: '子' },
  ], ROOT_WORKSPACE);
  const catalog = await readDeepseekCatalog(context);
  const child = catalog.threads.find((thread) => thread.threadId === 'child');
  assert.ok(child, '子智能体会话应出现在目录里');
  assert.equal(child.subagent, true);
  assert.equal(child.parentSessionId, 'root');
  assert.equal(child.rootThreadId, 'root');
  assert.equal(child.delegationDepth, 1);
  assert.match(child.threadTitle, /主对话/);
  assert.equal(catalog.threads.find((thread) => thread.threadId === 'root').subagent, undefined);
});
