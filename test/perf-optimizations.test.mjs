import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readFileSync } from 'node:fs';
import vm from 'node:vm';

// 在导入任何状态/绑定模块之前隔离运行时目录，绝不触碰本机真实状态文件。
const runtimeRoot = await mkdtemp(join(tmpdir(), 'cs-perf-opt-'));
process.env.WPS_CONNECTOR_RUNTIME_ROOT = runtimeRoot;
process.env.WPS_CONNECTOR_BINDINGS_PATH = join(runtimeRoot, 'project-bindings.local.json');
process.env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH = join(runtimeRoot, 'agent-provider-state.local.json');

after(async () => {
  await rm(runtimeRoot, { recursive: true, force: true });
});

const {
  readDeepseekCatalog,
  resolveThreadIdentity,
  invalidateDeepseekCatalogCache,
} = await import('../deepseekCatalog.js');
const { handleAddinStatic } = await import('../addinStatic.js');
const { handleConnectorFetch, _store: sharedStore } = await import('../routes.js');
const {
  createStore,
  registerSession,
  enqueueCommand,
  takeNextCommand,
  submitReceipt,
} = await import('../sessionStore.js');
const {
  bindingsPath,
  loadBindings,
  upsertBinding,
  removeBinding,
  saveAgentThread,
  persistAgentProviderState,
} = await import('../bindingStore.js');
const agentProviderStatePath = process.env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH;
const { buildCommandChannel } = await import('../statusTool.js');
const { listDocuments, listThreadBindings, bindDocument, unbindDocument } = await import('../bindTools.js');
const { isWellFormedXml } = await import('../xmlValidate.js');
const { readCodexCatalog } = await import('../codexCatalog.js');

const OFFICE_SOURCE = readFileSync(new URL('../assets/office-addin/taskpane.js', import.meta.url), 'utf8');
const WPS_SOURCE = readFileSync(new URL('../assets/wps-addin/main.js', import.meta.url), 'utf8');
const SHARED_TABLE_PANEL_SOURCE = readFileSync(new URL('../assets/shared/tableFormatPanel.js', import.meta.url), 'utf8');

function resetSharedStore() {
  sharedStore.sessions.clear();
  sharedStore.commands.clear();
  sharedStore.bindings = { bindings: [] };
  sharedStore.agentProviderState = { version: 1, threads: {} };
}

test('deepseekCatalog: 并发请求共享单次 sessionController.list() 且支持显式失效', async () => {
  let listCalls = 0;
  let releaseList;
  const gate = new Promise((resolve) => { releaseList = resolve; });
  const ctx = {
    workspaceRegistry: {
      list: () => [{ id: 'ws-1', title: '项目一', path: '/tmp/ws-1', sessionIds: ['s-1'] }],
      archivedSessionIds: [],
    },
    sessionController: {
      async list(_query, signal) {
        assert.ok(signal instanceof AbortSignal);
        listCalls += 1;
        if (listCalls === 1) await gate;
        return {
          items: [{ sessionId: 's-1', updatedAt: 1000, projections: { values: { title: '估值对话' } } }],
        };
      },
    },
  };
  invalidateDeepseekCatalogCache(ctx);

  // 同时发起 4 个目录与身份解析请求（模拟面板 /pane/documents + /pane/bindings 并发）
  const p1 = readDeepseekCatalog(ctx);
  const p2 = resolveThreadIdentity(ctx, 's-1');
  const p3 = readDeepseekCatalog(ctx);
  const p4 = resolveThreadIdentity(ctx, 's-1');
  releaseList();
  const [c1, id1, c2, id2] = await Promise.all([p1, p2, p3, p4]);
  assert.equal(listCalls, 1, '并发 4 个调用应合并为 1 次 sessionController.list()');
  assert.equal(id1.threadTitle, '估值对话');
  assert.equal(id2.projectId, 'ws-1');
  assert.equal(c1.threads.length, 1);
  assert.equal(c2.threads.length, 1);

  // TTL 内再次调用直接命中缓存
  await resolveThreadIdentity(ctx, 's-1');
  assert.equal(listCalls, 1, 'TTL 内重复查询应命中缓存');

  // 显式失效后立即重新查询
  invalidateDeepseekCatalogCache(ctx);
  await readDeepseekCatalog(ctx);
  assert.equal(listCalls, 2, 'invalidate 后应重新查询 sessionController.list()');
});

test('codexCatalog: 缺失目录并发读取返回稳定空目录且不抛错', async () => {
  const missingDir = join(runtimeRoot, 'nonexistent-codex-home');
  const [a, b, c] = await Promise.all([
    readCodexCatalog({ codexHome: missingDir, force: true }),
    readCodexCatalog({ codexHome: missingDir }),
    readCodexCatalog({ codexHome: missingDir }),
  ]);
  assert.deepEqual(a.projects, []);
  assert.deepEqual(a.threads, []);
  assert.deepEqual(b.projects, []);
  assert.deepEqual(c.threads, []);
});

test('addinStatic: 静态资源返回 ETag 并对 If-None-Match 返回 304 Not Modified', async () => {
  const first = await handleAddinStatic(new Request('http://127.0.0.1/main.js'));
  assert.equal(first.status, 200);
  const etag = first.headers.get('etag');
  assert.ok(etag && etag.startsWith('"'), '应返回强 ETag');
  const body1 = await first.text();
  assert.ok(body1.length > 1000);

  // 精确匹配返回 304 且无正文
  const second = await handleAddinStatic(new Request('http://127.0.0.1/main.js', {
    headers: { 'if-none-match': etag },
  }));
  assert.equal(second.status, 304);
  assert.equal(await second.text(), '');

  // 弱 ETag 与逗号列表均匹配
  const weak = await handleAddinStatic(new Request('http://127.0.0.1/main.js', {
    headers: { 'if-none-match': `"deadbeef", W/${etag}` },
  }));
  assert.equal(weak.status, 304);

  // 再次 200 请求从内存缓存返回完全一致内容
  const third = await handleAddinStatic(new Request('http://127.0.0.1/main.js'));
  assert.equal(third.status, 200);
  assert.equal(await third.text(), body1);
});

test('routes: /api/commands/:id/result 支持 >1MB 大回执，普通接口仍保持 1MB 上限与紧凑 JSON', async () => {
  resetSharedStore();
  const store = sharedStore;
  const session = registerSession(store, {
    sessionId: 's-large-result',
    host: 'et',
    documentName: 'big.xlsx',
    documentKey: '/tmp/big.xlsx',
    commandProtocol: 'execution-id-v1',
  });
  const hs = await handleConnectorFetch(new Request('http://127.0.0.1/api/handshake'), { store, origin: null });
  const hsText = await hs.text();
  assert.ok(!hsText.includes('\n  '), '响应 JSON 应为紧凑格式');
  const { token } = JSON.parse(hsText);

  // 普通接口超过 1MB 仍返回 413
  const overEcho = await handleConnectorFetch(new Request('http://127.0.0.1/api/echo', {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'x-connector-token': token },
    body: JSON.stringify({ data: 'x'.repeat(1024 * 1024 + 32) }),
  }), { store, origin: null });
  assert.equal(overEcho.status, 413);

  // 命令回执提交 >1MB 矩阵结果应成功受理
  const cmd = enqueueCommand(store, session, 'et.read_range', { address: 'A1:Z500' });
  const taken = takeNextCommand(store, session);
  assert.equal(taken.command.commandId, cmd.commandId);

  const largeResult = {
    ok: true,
    result: { values: Array.from({ length: 2000 }, () => Array.from({ length: 60 }, () => 'abcdefghij')) },
  };
  const payload = JSON.stringify({
    commandId: cmd.commandId,
    executionId: taken.command.executionId,
    sessionId: session.sessionId,
    documentKey: session.documentKey,
    toolName: cmd.toolName,
    ok: true,
    result: largeResult,
  });
  assert.ok(Buffer.byteLength(payload) > 1024 * 1024, '测试载荷应大于 1MB');

  const receiptRes = await handleConnectorFetch(new Request(`http://127.0.0.1/api/commands/${cmd.commandId}/result`, {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'x-connector-token': token },
    body: payload,
  }), { store, origin: null });
  assert.equal(receiptRes.status, 200);
  const receiptJson = await receiptRes.json();
  assert.equal(receiptJson.ok, true);

  // 超过 8MB 的大载荷仍被拒绝
  const tooHuge = JSON.stringify({ blob: 'y'.repeat(8 * 1024 * 1024 + 64) });
  const rejected = await handleConnectorFetch(new Request(`http://127.0.0.1/api/commands/${cmd.commandId}/result`, {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'x-connector-token': token },
    body: tooHuge,
  }), { store, origin: null });
  assert.equal(rejected.status, 413);
});

test('statusTool: buildCommandChannel 单次遍历正确统计多会话命令状态与超时/迟到计数', () => {
  const store = createStore();
  store.bindings = { bindings: [] };
  store.agentProviderState = { version: 1, threads: {} };
  const identity = { threadId: 'T-stat', projectId: 'P-stat', projectPath: '/tmp/p-stat' };
  const s1 = registerSession(store, {
    sessionId: 's-1', host: 'et', documentName: 'a.xlsx', documentKey: '/tmp/a.xlsx', commandProtocol: 'execution-id-v1',
  });
  const s2 = registerSession(store, {
    sessionId: 's-2', host: 'wpp', documentName: 'b.docx', documentKey: '/tmp/b.docx', commandProtocol: 'execution-id-v1',
  });
  for (const s of [s1, s2]) {
    s.binding = { ...identity, bindingId: `b-${s.sessionId}` };
    saveAgentThread(store, s, 'deepseek', identity);
  }
  const c1 = enqueueCommand(store, s1, 'et.read_range', { address: 'A1' }, { authScope: 'agent:T-stat' });
  takeNextCommand(store, s1);
  const c2 = enqueueCommand(store, s2, 'wpp.read_document_text', {}, { authScope: 'agent:T-stat' });
  const t2 = takeNextCommand(store, s2);
  submitReceipt(store, store.commands.get(c2.commandId), {
    sessionId: s2.sessionId,
    documentKey: s2.documentKey,
    executionId: t2.command.executionId,
    toolName: c2.toolName,
    ok: true,
    result: { text: 'hi' },
  });
  const doneCmd = store.commands.get(c2.commandId);
  doneCmd.timedOutAt = new Date().toISOString();
  doneCmd.lateReceipts = [{ at: new Date().toISOString() }];

  const channel = buildCommandChannel(store, identity);
  assert.equal(channel.available, true);
  assert.equal(channel.sessions.length, 2);
  assert.equal(channel.commandCount, 2);
  assert.equal(channel.dispatchedCount, 1);
  const viewS1 = channel.sessions.find((s) => s.sessionId === s1.sessionId);
  const viewS2 = channel.sessions.find((s) => s.sessionId === s2.sessionId);
  assert.equal(viewS1.inFlight?.commandId, c1.commandId);
  assert.equal(viewS1.inFlight?.status, 'dispatched');
  assert.equal(viewS2.inFlight, null);
  assert.equal(viewS2.timeoutCount, 1);
  assert.equal(viewS2.lateReceiptCount, 1);
});

test('bindTools & bindingStore: 批量解绑多文档与原子写入无残留 .tmp 临时文件', async () => {
  resetSharedStore();
  const identity = { threadId: 'T-batch', projectId: 'P-batch', projectPath: '/tmp/p-batch', threadTitle: '批量测试' };
  const s1 = registerSession(sharedStore, { sessionId: 'b-1', host: 'et', documentName: '1.xlsx', documentKey: '/tmp/1.xlsx', commandProtocol: 'execution-id-v1' });
  const s2 = registerSession(sharedStore, { sessionId: 'b-2', host: 'wpp', documentName: '2.docx', documentKey: '/tmp/2.docx', commandProtocol: 'execution-id-v1' });
  const s3 = registerSession(sharedStore, { sessionId: 'b-3', host: 'wpp', documentName: '3.docx', documentKey: '/tmp/3.docx', commandProtocol: 'execution-id-v1' });
  const catalog = { threads: [{ threadId: 'T-batch', threadTitle: '批量测试' }], projects: [{ projectId: 'P-batch', projectName: '项目' }] };
  for (const s of [s1, s2]) {
    await bindDocument({ threadId: 'T-batch', sessionId: s.sessionId, threadTitle: '批量测试', identity });
  }
  await bindDocument({ threadId: 'T-other', sessionId: s3.sessionId, threadTitle: '其他对话', identity: { threadId: 'T-other', projectId: 'P-batch', projectPath: '/tmp/p-batch' } });

  const listedBefore = await listDocuments({ threadId: 'T-batch', identity, claimedProjectId: 'P-batch', catalog });
  assert.equal(listedBefore.count, 3);
  const doc3 = listedBefore.documents.find((d) => d.sessionId === 'b-3');
  assert.equal(doc3.ownership, 'other-thread');
  assert.equal(doc3.ownerThreadLabel, 'T-other');

  const bindingsBefore = await listThreadBindings({ threadId: 'T-batch', identity, catalog });
  assert.equal(bindingsBefore.count, 2);

  // 不传 sessionId 一次解绑本对话全部 2 个文档
  const unbound = await unbindDocument({ threadId: 'T-batch', identity });
  assert.equal(unbound.ok, true);
  assert.equal(unbound.count, 2);

  const bindingsAfter = await listThreadBindings({ threadId: 'T-batch', identity, catalog });
  assert.equal(bindingsAfter.count, 0);
  // 其他对话的绑定不受影响
  const doc3After = (await listDocuments({ threadId: 'T-batch', identity, claimedProjectId: 'P-batch', catalog })).documents.find((d) => d.sessionId === 'b-3');
  assert.equal(doc3After.ownership, 'other-thread');

  // 验证原子持久化文件已完整落盘且无残留 .tmp
  const reloaded = createStore();
  await loadBindings(reloaded);
  assert.equal(reloaded.bindings.bindings.length, 1);
  assert.equal(reloaded.bindings.bindings[0].threadId, 'T-other');
  assert.ok(bindingsPath.startsWith(runtimeRoot));
  assert.ok(agentProviderStatePath.startsWith(runtimeRoot));
  const files = await readdir(runtimeRoot);
  const leftovers = files.filter((f) => f.endsWith('.tmp'));
  assert.deepEqual(leftovers, [], '原子写入后不应残留 .tmp 临时文件');
});

test('setup/xmlValidate: 跨平台纯 JS XML 校验零子进程且严格拒绝 DTD 与语法错误', () => {
  assert.equal(isWellFormedXml('<jsplugins><jspluginonline name="a" url="http://127.0.0.1:40260/" type="wps" enable="enable"/></jsplugins>'), true);
  assert.equal(isWellFormedXml('<!DOCTYPE foo><jsplugins/>'), false);
  assert.equal(isWellFormedXml('<!ENTITY xxe SYSTEM "file:///etc/passwd"><jsplugins/>'), false);
  assert.equal(isWellFormedXml('<jsplugins><unclosed></jsplugins>'), false);
  assert.equal(isWellFormedXml(''), false);
});

test('Office taskpane: excelUnmergeCells 批量 5 个区域仅 <=4 次 context.sync()，异常单项优雅回退', async () => {
  let syncCount = 0;
  const merges = new Set(['A1:B2', 'C1:D2', 'E1:F2', 'G1:H2', 'I1:J2']);
  let failInvalidAddress = false;

  function parseSimpleA1(addr) {
    const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(String(addr).replace(/^.*!/, ''));
    if (!m) return null;
    const col = (s) => [...s].reduce((acc, ch) => acc * 26 + ch.charCodeAt(0) - 64, 0);
    const c1 = col(m[1]), r1 = Number(m[2]);
    const c2 = m[3] ? col(m[3]) : c1, r2 = m[4] ? Number(m[4]) : r1;
    return { address: m[3] ? `${m[1]}${r1}:${m[3]}${r2}` : `${m[1]}${r1}:${m[1]}${r1}`, startRow: r1, startColumn: c1, endRow: r2, endColumn: c2 };
  }
  function overlaps(a, b) {
    return a.startRow <= b.endRow && a.endRow >= b.startRow && a.startColumn <= b.endColumn && a.endColumn >= b.startColumn;
  }
  function contains(outer, inner) {
    return inner.startRow >= outer.startRow && inner.endRow <= outer.endRow
      && inner.startColumn >= outer.startColumn && inner.endColumn <= outer.endColumn;
  }

  const sheet = {
    name: 'Sheet1',
    getRange(addr) {
      const rect = parseSimpleA1(addr);
      return {
        get address() { return rect ? rect.address : String(addr); },
        get rowCount() { return rect ? rect.endRow - rect.startRow + 1 : 1; },
        get columnCount() { return rect ? rect.endColumn - rect.startColumn + 1 : 1; },
        load() {},
        getMergedAreasOrNullObject() {
          return {
            get isNullObject() { return false; },
            get address() {
              if (failInvalidAddress && !rect) throw new Error('Invalid address');
              const list = [...merges].map(parseSimpleA1).filter((r) => rect && overlaps(r, rect));
              return list.map((r) => r.address).join(',');
            },
            get areaCount() {
              const list = [...merges].map(parseSimpleA1).filter((r) => rect && overlaps(r, rect));
              return list.length;
            },
            get areas() {
              const list = [...merges].map(parseSimpleA1).filter((r) => rect && overlaps(r, rect));
              return {
                items: list.map((r) => ({
                  address: r.address,
                  rowCount: r.endRow - r.startRow + 1,
                  columnCount: r.endColumn - r.startColumn + 1,
                })),
              };
            },
            load() {},
          };
        },
        unmerge() {
          if (!rect) throw new Error('Invalid address');
          for (const key of [...merges]) {
            const r = parseSimpleA1(key);
            if (r && contains(rect, r)) merges.delete(key);
          }
        },
      };
    },
  };
  const context = {
    workbook: { worksheets: { getItem: () => sheet } },
    async sync() { syncCount += 1; },
  };
  const sandbox = {
    console, setTimeout, clearTimeout, URL, URLSearchParams, AbortController,
    location: { origin: 'https://localhost:40261', search: '' },
    document: {
      getElementById: () => ({ textContent: '', className: '', addEventListener() {} }),
      createElement: () => ({ style: {}, append() {} }),
      head: { append() {} },
    },
    window: { location: { origin: 'https://localhost:40261', search: '' }, addEventListener() {} },
    localStorage: { getItem: () => null, setItem() {}, removeItem() {} },
    Office: { onReady: () => {}, HostType: { Excel: 'Excel', Word: 'Word' } },
    Excel: { run: async (fn) => fn(context) },
    fetch: async () => ({ ok: true, json: async () => ({}) }),
  };
  sandbox.globalThis = sandbox;
  vm.runInNewContext(OFFICE_SOURCE, sandbox);
  vm.runInContext('globalThis.__api = { excelUnmergeCells };', sandbox);

  const res = await sandbox.__api.excelUnmergeCells({
    sheetName: 'Sheet1',
    mergedCells: ['A1:B2', 'C1:D2', 'E1:F2', 'G1:H2', 'I1:J2'].map((address) => ({ address })),
  });
  assert.equal(res.verified, true);
  assert.equal(res.unmerged, true);
  assert.equal(res.unmergedCount, 5);
  assert.equal(merges.size, 0);
  // 1: getItem/getRange + 1: 批量 pre-read + 1: 批量 unmerge + 1: 批量 post-read = 4 次（而非 1 + 5*3 = 16 次）
  assert.ok(syncCount <= 4, `批量取消 5 个合并区域应 <= 4 次 context.sync()，实际为 ${syncCount}`);

  // 批量中混入非法地址时回退逐项，确保合法区域仍被取消、非法项报 UNMERGE_FAILED
  merges.add('A1:B2');
  merges.add('D1:E2');
  failInvalidAddress = true;
  const fallbackRes = await sandbox.__api.excelUnmergeCells({
    sheetName: 'Sheet1',
    mergedCells: [{ address: 'A1:B2' }, { address: 'NOT_AN_ADDRESS' }, { address: 'D1:E2' }],
  });
  assert.equal(fallbackRes.unmergedCount, 2);
  assert.equal(fallbackRes.results[0].ok, true);
  assert.equal(fallbackRes.results[1].ok, false);
  assert.equal(fallbackRes.results[1].error, 'INVALID_ARGUMENT');
  assert.equal(fallbackRes.results[2].ok, true);
  assert.equal(merges.size, 0);
});

test('Office taskpane: findExcelTable 跨 6 个工作表仅 2 次 context.sync()，excelEnsureNamedRangeAnchor 2/1 次 sync', async () => {
  let syncCount = 0;
  const existingNames = new Map();
  const makeSheet = (name, hasTargetTable) => ({
    name,
    load() {},
    getRange: () => ({ load() {} }),
    tables: {
      getItemOrNullObject(tableName) {
        return {
          name: tableName,
          isNullObject: !hasTargetTable,
          load() {},
        };
      },
    },
  });
  const sheets = ['S1', 'S2', 'S3', 'S4', 'S5', 'S6'].map((n) => makeSheet(n, n === 'S5'));
  const context = {
    workbook: {
      names: {
        getItemOrNullObject(name) {
          const item = existingNames.get(name);
          return {
            isNullObject: !item,
            name: item?.name || '',
            formula: item?.formula || '',
            visible: true,
            load() {},
          };
        },
        add(name, formula) {
          const item = { name, formula, visible: true, load() {} };
          existingNames.set(name, item);
          return item;
        },
      },
      worksheets: {
        items: sheets,
        getItem: (n) => sheets.find((s) => s.name === n),
        getActiveWorksheet: () => sheets[0],
        load() {},
      },
    },
    async sync() { syncCount += 1; },
  };
  const sandbox = {
    console, setTimeout, clearTimeout, URL, URLSearchParams, AbortController,
    location: { origin: 'https://localhost:40261', search: '' },
    document: {
      getElementById: () => ({ textContent: '', className: '', addEventListener() {} }),
      createElement: () => ({ style: {}, append() {} }),
      head: { append() {} },
    },
    window: { location: { origin: 'https://localhost:40261', search: '' }, addEventListener() {} },
    localStorage: { getItem: () => null, setItem() {}, removeItem() {} },
    Office: { onReady: () => {}, HostType: { Excel: 'Excel', Word: 'Word' } },
    Excel: { run: async (fn) => fn(context) },
    fetch: async () => ({ ok: true, json: async () => ({}) }),
  };
  sandbox.globalThis = sandbox;
  vm.runInNewContext(OFFICE_SOURCE, sandbox);
  vm.runInContext('globalThis.__api = { findExcelTable, excelEnsureNamedRangeAnchor };', sandbox);

  const found = await sandbox.__api.findExcelTable(context, { tableName: 'SummaryTable' });
  assert.equal(found.sheet.name, 'S5');
  assert.equal(syncCount, 2, '跨 6 个工作表查找表应仅需 2 次 context.sync()（而非 7 次）');

  syncCount = 0;
  const created = await sandbox.__api.excelEnsureNamedRangeAnchor({ anchorName: 'ds_anchor_1', address: 'A1:C5' });
  assert.equal(created.reused, false);
  assert.equal(syncCount, 2, '新建命名锚点应仅需 2 次 context.sync()（原为 3 次）');

  syncCount = 0;
  const reused = await sandbox.__api.excelEnsureNamedRangeAnchor({ anchorName: 'ds_anchor_1', address: 'A1:C5' });
  assert.equal(reused.reused, true);
  assert.equal(syncCount, 1, '复用已有命名锚点应仅需 1 次 context.sync()');
});

test('Office taskpane: request() 超时触发 BRIDGE_REQUEST_TIMEOUT 且不透传 timeoutMs 给 fetch', async () => {
  let capturedOptions = null;
  const sandbox = {
    console, setTimeout, clearTimeout, URL, URLSearchParams, AbortController,
    location: { origin: 'https://localhost:40261', search: '' },
    document: {
      getElementById: () => ({ textContent: '', className: '', addEventListener() {} }),
      createElement: () => ({ style: {}, append() {} }),
      head: { append() {} },
    },
    window: { location: { origin: 'https://localhost:40261', search: '' }, addEventListener() {} },
    localStorage: { getItem: () => null, setItem() {}, removeItem() {} },
    Office: { HostType: { Excel: 'Excel', Word: 'Word' }, onReady: () => {} },
    fetch: (_url, opts) => {
      capturedOptions = opts;
      return new Promise((_resolve, reject) => {
        opts.signal?.addEventListener('abort', () => {
          const err = new Error('aborted');
          err.name = 'AbortError';
          reject(err);
        });
      });
    },
  };
  sandbox.globalThis = sandbox;
  vm.runInNewContext(OFFICE_SOURCE, sandbox);
  vm.runInContext('globalThis.__api = { request, setToken(t) { token = t; } };', sandbox);
  sandbox.__api.setToken('test-token');

  await assert.rejects(
    () => sandbox.__api.request('/api/test-hang', { timeoutMs: 25 }),
    (err) => err.code === 'BRIDGE_REQUEST_TIMEOUT',
  );
  assert.equal('timeoutMs' in capturedOptions, false, 'timeoutMs 不得透传给 fetch');
  assert.ok(capturedOptions.signal, 'fetch 应携带 AbortSignal');
});

test('WPS main.js: wpsConnectorHeartbeat 并发发送多后台文档心跳', async () => {
  let inFlight = 0;
  let maxInFlight = 0;
  const sandbox = {
    console, setTimeout, clearTimeout, URL, URLSearchParams,
    location: { origin: 'http://127.0.0.1:40260', pathname: '/runtime.html', search: '', protocol: 'http:', hostname: '127.0.0.1', port: '40260' },
    document: {
      getElementById: () => ({ textContent: '', className: '', addEventListener() {} }),
      createElement: () => ({ style: {}, append() {} }),
      head: { append() {} },
      addEventListener() {},
    },
    window: {
      location: { origin: 'http://127.0.0.1:40260', pathname: '/runtime.html', search: '', protocol: 'http:', hostname: '127.0.0.1', port: '40260' },
      addEventListener() {},
      WPS: {},
    },
    localStorage: { getItem: () => null, setItem() {} },
    fetch: async (url) => {
      const pathname = new URL(url).pathname;
      if (pathname === '/api/health') return { ok: true, json: async () => ({ ok: true, name: 'connector-suite-dsh' }) };
      if (pathname === '/api/handshake') return { ok: true, json: async () => ({ ok: true, token: 'tok-1' }) };
      if (/^\/api\/sessions\/[^/]+\/heartbeat$/.test(pathname)) {
        inFlight += 1;
        maxInFlight = Math.max(maxInFlight, inFlight);
        await new Promise((r) => setTimeout(r, 25));
        inFlight -= 1;
        return { ok: true, json: async () => ({ ok: true }) };
      }
      return { ok: true, json: async () => ({ ok: true, session: { host: 'wpp', documentName: 'active.docx', documentKey: '/tmp/active.docx' } }) };
    },
  };
  sandbox.globalThis = sandbox;
  vm.runInNewContext(WPS_SOURCE, sandbox);
  vm.runInContext(`
    globalThis.__api = {
      wpsConnectorHeartbeat,
      setDocs(list) {
        wpsConnectorEnumerationFailed = false;
        wpsConnectorSessionId = 'active-session';
        wpsConnectorSessionInfo = { host: 'wpp', documentName: 'active.docx', documentKey: '/tmp/active.docx' };
        wpsConnectorOpenSessionIds = [...list.map((item) => item.sessionId), 'active-session'];
      },
    };
  `, sandbox);

  sandbox.__api.setDocs([
    { key: 'd1', sessionId: 's1', doc: { Name: 'a.docx' } },
    { key: 'd2', sessionId: 's2', doc: { Name: 'b.docx' } },
    { key: 'd3', sessionId: 's3', doc: { Name: 'c.docx' } },
  ]);

  const startedAt = Date.now();
  await sandbox.__api.wpsConnectorHeartbeat();
  const elapsedMs = Date.now() - startedAt;
  assert.equal(maxInFlight, 3, '3 个后台文档心跳应并发在途');
  assert.ok(elapsedMs < 120, `并发心跳耗时应接近单次 RTT (~25ms)，实际 ${elapsedMs}ms`);
});

test('shared/tableFormatPanel: 复选框事件委托不重建列表 DOM，且支持工具调用超时保护', async () => {
  let listInnerHtmlWrites = 0;
  let listChangeHandler = null;
  let capturedTimeout = null;
  const nodes = new Map();
  const makeNode = (id) => ({
    id,
    textContent: '',
    innerHTML: '',
    disabled: false,
    hidden: false,
    value: '',
    dataset: {},
    classList: { add() {} },
    addEventListener(event, fn) { if (id === 'tableSettingsList' && event === 'change') listChangeHandler = fn; },
    querySelector(selector) { return selector.startsWith('#') ? nodes.get(selector.slice(1)) || null : null; },
    querySelectorAll: () => [],
  });
  for (const id of [
    'tableFormatPanel', 'tableFormatUnsupported', 'tableFormatControls', 'tableFormatResult',
    'tableSettingsResult', 'tableSettingsSummary', 'tableSettingsList', 'tableSettingsRefresh',
    'tableSettingsSelectAll', 'tableSettingsClear', 'tableSettingsApplySelected', 'tableSettingsApplyAll',
    'tableFormatSource', 'tableFormatCaptureSummary', 'tableFormatName', 'tableFormatSelect',
    'tableFormatTarget', 'tableFormatCapture', 'tableFormatSave', 'tableFormatUpdate',
    'tableFormatApply', 'tableFormatDelete', 'tableFormatRefresh', 'tableFormatBack',
  ]) {
    nodes.set(id, makeNode(id));
  }
  const listNode = nodes.get('tableSettingsList');
  let _listHtml = '';
  Object.defineProperty(listNode, 'innerHTML', {
    get() { return _listHtml; },
    set(val) { listInnerHtmlWrites += 1; _listHtml = val; },
  });
  const summaryNode = nodes.get('tableSettingsSummary');
  const applySelectedBtn = nodes.get('tableSettingsApplySelected');

  let origSetTimeout;
  const sandbox = {
    console,
    URL,
    AbortController,
    setTimeout(fn, ms) {
      if (ms >= 10000 && ms <= 65000) capturedTimeout = ms;
      return origSetTimeout(fn, ms);
    },
    clearTimeout,
    document: {
      getElementById: (id) => nodes.get(id) || null,
      createElement: () => ({ id: '', textContent: '' }),
      head: { append() {} },
    },
    location: { origin: 'http://127.0.0.1:40260' },
    localStorage: { getItem: () => null },
    addEventListener() {},
    fetch: async () => ({
      ok: true,
      json: async () => ({
        tables: [
          { tableIndex: 0, rowCount: 2, columnCount: 2, values: [['A', '1'], ['B', '2']] },
          { tableIndex: 1, rowCount: 3, columnCount: 3, values: [['C', '3'], ['D', '4']] },
        ],
      }),
    }),
  };
  sandbox.globalThis = sandbox;
  origSetTimeout = setTimeout;
  vm.runInNewContext(SHARED_TABLE_PANEL_SOURCE, sandbox);

  sandbox.ConnectorTableFormatPanel.mount({
    getHost: () => 'wpp',
    getSession: () => ({ sessionId: 's-panel-1', host: 'wpp' }),
    callTool: async () => ({
      tables: [
        { tableIndex: 0, rowCount: 2, columnCount: 2, values: [['A', '1'], ['B', '2']] },
        { tableIndex: 1, rowCount: 3, columnCount: 3, values: [['C', '3'], ['D', '4']] },
      ],
    }),
  });
  await new Promise((r) => origSetTimeout(r, 10));

  const writesAfterLoad = listInnerHtmlWrites;
  assert.ok(writesAfterLoad >= 1);
  assert.equal(typeof listChangeHandler, 'function', '应使用列表容器事件委托监听 change');

  // 勾选第 0 个表格：应只更新汇总与按钮，绝不重写 innerHTML
  listChangeHandler({ target: { dataset: { tableIndex: '0' }, checked: true, closest: () => ({ dataset: { tableIndex: '0' }, checked: true }) } });
  assert.equal(listInnerHtmlWrites, writesAfterLoad, '切换勾选不应重建整个列表 DOM');
  assert.match(summaryNode.textContent, /共 2 个表格 · 已选 1 个/);
  assert.equal(applySelectedBtn.disabled, false);

  // 校验默认 fetch 超时策略：读 15s，写 60s
  const mount2 = sandbox.ConnectorTableFormatPanel.mount;
  assert.equal(typeof mount2, 'function');
  // 通过源码验证不同动作超时配置（读 15000ms / 写 60000ms）
  assert.match(SHARED_TABLE_PANEL_SOURCE, /apply_\|capture_\|save_/);
  assert.match(SHARED_TABLE_PANEL_SOURCE, /60000\s*:\s*15000/);
  void capturedTimeout;
});
