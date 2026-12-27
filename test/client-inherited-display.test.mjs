// 面板上的子智能体继承显示：离线测试，不依赖 DSH、不起端口、不碰本机真实数据。
// 两个层面：
//   1. client.js 的渲染——用极小 React 替身把面板渲染成树（手法同 test/client-setup-ui.test.mjs），
//      在树上找文字和 class，验证「当前对话」的继承行和文档列表里子智能体条目的显示。
//   2. paneRoutes.js 的接口——用假 dshContext（workspaceRegistry + sessionController）直调
//      handlePaneFetch，验证 /pane/documents 响应的 identity 带继承字段、根对话不带 inherited:true。
// 绑定状态落盘文件由 WPS_CONNECTOR_RUNTIME_ROOT 指到临时目录。
// 说明：面板组件会留下 setInterval 轮询句柄，跑法沿用 client-setup-ui.test.mjs 的
// 自管小跑法 + 末尾 process.exit，不用 node --test 的 runner（runner 会等句柄清空，直接挂住）。
import { strict as assert } from 'node:assert';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { dirname } from 'node:path';

const here = dirname(fileURLToPath(import.meta.url));

// ---------- 第一部分：client.js 渲染 ----------

const clientSource = await readFile(join(here, '..', 'client.js'), 'utf8');

// 用 data: URL 求值，避开 ESM 模块缓存，也不需要往全局塞 window/document。
{
  const dataUrl = 'data:text/javascript;base64,' + Buffer.from(
    `globalThis.window = { __ModuleLoader__: { load: (m) => { globalThis.__csClient = m; } } };\n${clientSource}`,
    'utf8',
  ).toString('base64');
  await import(dataUrl);
}
const captured = globalThis.__csClient;
assert.ok(captured && typeof captured.factory === 'function', 'client.js 应当通过 __ModuleLoader__.load 交出 factory');

// ---------- 极小 React 替身（同 client-setup-ui.test.mjs 的做法） ----------
function isClassComponent(type) {
  return typeof type === 'function' && type.prototype && typeof type.prototype.render === 'function';
}

function createRuntime() {
  const states = [];
  const pendingEffects = [];
  let cursor = 0;
  let dirty = false;
  const React = {
    Component: class { constructor(props) { this.props = props || {}; this.state = {}; } },
    createElement(type, props, ...children) {
      const flat = children.flat(Infinity).filter((c) => c !== null && c !== undefined && c !== false && c !== true);
      const next = { ...(props || {}) };
      if (!('children' in next)) {
        next.children = flat.length === 1 ? flat[0] : flat;
      }
      return { type, props: next, children: flat };
    },
    useState(init) {
      const idx = cursor;
      cursor += 1;
      if (!(idx in states)) states[idx] = typeof init === 'function' ? init() : init;
      const set = (value) => {
        const next = typeof value === 'function' ? value(states[idx]) : value;
        if (!Object.is(next, states[idx])) { states[idx] = next; dirty = true; }
      };
      return [states[idx], set];
    },
    useEffect(effect) { pendingEffects.push(effect); },
    useCallback(fn) { return fn; },
    useRef(init) { return { current: init }; },
  };
  return {
    React,
    render(component, props) {
      cursor = 0;
      dirty = false;
      pendingEffects.length = 0;
      const tree = expand(component(props || {}));
      return { tree, effects: pendingEffects.slice() };
    },
    consumeDirty() { const d = dirty; dirty = false; return d; },
  };
}

/** 像 React 那样把函数组件 / 类组件就地展开成宿主元素树。 */
function expand(node) {
  if (node === null || node === undefined || typeof node !== 'object') return node;
  if (Array.isArray(node)) return node.map(expand);
  if (typeof node.type === 'function') {
    const rendered = isClassComponent(node.type)
      ? new node.type(node.props).render()
      : node.type(node.props);
    return expand(rendered);
  }
  return { ...node, children: (node.children || []).map(expand) };
}

function collect(node, out = { texts: [], elements: [] }) {
  if (node === null || node === undefined || typeof node === 'boolean') return out;
  if (typeof node === 'string' || typeof node === 'number') { out.texts.push(String(node)); return out; }
  if (Array.isArray(node)) { node.forEach((child) => collect(child, out)); return out; }
  out.elements.push(node);
  if (node.props && node.props.title) out.texts.push(String(node.props.title));
  (node.children || []).forEach((child) => collect(child, out));
  return out;
}

const settle = async () => { for (let i = 0; i < 200; i += 1) await Promise.resolve(); };

/** 挂上面板并跑到稳定；fetch 按路径返回给定载荷。返回树上的文字、元素和 cs-inherited 元素。 */
async function mount({ docsPayload, bindingsPayload = { ok: true, bindings: [] }, statusPayload, setupPayload }) {
  const runtime = createRuntime();
  const require = (name) => {
    if (name === 'react') return runtime.React;
    throw new Error('测试里不该 require ' + name);
  };
  const mod = captured.factory(require);

  globalThis.fetch = async (url) => {
    const path = String(url);
    const payload = path.endsWith('/pane/status') ? statusPayload
      : path.endsWith('/pane/documents') ? docsPayload
        : path.endsWith('/pane/bindings') ? bindingsPayload
          : path.endsWith('/pane/setup/check') ? setupPayload
            : {};
    return { ok: true, status: 200, json: async () => payload };
  };

  let Panel = null;
  const ctx = {
    slots: {
      inject: (_slot, fn) => { fn(); },
      register: (_name, component) => { if (!Panel) Panel = component; },
      entries: () => [{ options: { key: 'connector-suite' } }],
    },
    locale: { register: () => {}, bind: () => () => '连接器' },
    effect: (fn) => { const off = fn(); return typeof off === 'function' ? off : () => {}; },
    inject: () => {},
    get: () => null,
    // 面板从这里拿「客户端当前对话」声明：给个非空会话号，当前对话区块才会渲染。
    sidebarRight: { mounted: { getSnapshot: () => 'fake-thread', subscribe: () => () => {} } },
  };
  mod.apply(ctx);
  assert.ok(Panel, 'apply 应当把面板组件注册到 main 槽');

  let tree = null;
  for (let round = 0; round < 12; round += 1) {
    const rendered = runtime.render(Panel, {});
    tree = rendered.tree;
    rendered.effects.forEach((effect) => { try { effect(); } catch (_) { /* 卸载清理在这里无关 */ } });
    await settle();
    if (!runtime.consumeDirty()) break;
  }
  const out = collect(tree);
  return {
    text: out.texts.join('\n'),
    out,
    inheritedEls: out.elements.filter((el) => el.props
      && (el.props.class === 'cs-inherited' || el.props.className === 'cs-inherited')),
  };
}

const readySetup = {
  ok: true, ready: true,
  certificate: { state: 'ready', reason: null, ok: true, needsTrust: false },
  office: { installed: 2, total: 2, ok: true },
  wps: { registered: true, ok: true, loaded: { wps: true, et: true }, needsRestart: false },
};
const statusPayload = { ok: true, version: '0.0.0-test', bridges: [] };

// ---------- 自管小跑法（面板留有轮询句柄，末尾要 process.exit） ----------
let passed = 0;
const failures = [];
async function testCase(name, fn) {
  try { await fn(); passed += 1; console.log(`  ✓ ${name}`); }
  catch (error) { failures.push(name); console.log(`  ✗ ${name}\n    ${error?.message || error}`); }
}

console.log('当前对话区块');

const baseIdentity = { threadId: 'root-1234-abcd-5678', threadTitle: '主对话', projectId: 'project-1', projectName: '测试项目', projectPath: '/tmp/project-1' };

await testCase('当前对话：identity.inherited 存在时渲染出子智能体继承行', async () => {
  const panel = await mount({
    setupPayload: readySetup, statusPayload,
    docsPayload: {
      ok: true, documents: [],
      identity: { ...baseIdentity, actingThreadId: 'child-aaaa-1111-2222', rootThreadId: 'root-1234-abcd-5678', delegationDepth: 2, inherited: true, source: 'pane-request+catalog', trusted: true },
    },
  });
  // 行内容：子智能体号前 8 位、根对话号前 8 位、深度。
  assert.match(panel.text, /子智能体 child-aa/, '应显示 actingThreadId 前 8 位');
  assert.match(panel.text, /继承自 root-123/, '应显示 rootThreadId 前 8 位');
  assert.match(panel.text, /深度 2/, '应显示 delegationDepth');
  assert.ok(panel.inheritedEls.length >= 1, '继承行应带 cs-inherited class');
  assert.ok(panel.inheritedEls[0].props.style && panel.inheritedEls[0].props.style.background, '继承行应有内联底色样式');
  // class 与 className 都要给：真 React DOM 认 className，宿主 shim 渲染器认 class。
  assert.equal(panel.inheritedEls[0].props.class, 'cs-inherited');
  assert.equal(panel.inheritedEls[0].props.className, 'cs-inherited');
});

for (const inherited of [undefined, false, null]) {
  await testCase(`当前对话：inherited=${String(inherited)} 时不渲染继承行、不留空白`, async () => {
  const identity = { ...baseIdentity };
  if (inherited !== undefined) identity.inherited = inherited;
  const panel = await mount({
    setupPayload: readySetup, statusPayload,
    docsPayload: { ok: true, documents: [], identity: { ...identity, source: 'pane-request+catalog', trusted: true } },
  });
  // 普通「项目/对话」两行还在，不能因为继承行缺席把整块丢掉。
  assert.match(panel.text, /主对话/);
  assert.match(panel.text, /测试项目/);
  assert.doesNotMatch(panel.text, /继承自/);
  assert.doesNotMatch(panel.text, /深度/);
  assert.equal(panel.inheritedEls.length, 0, '不应有任何 cs-inherited 元素');
  });
}

console.log('打开着的文档区块');

await testCase('打开着的文档：子智能体条目不过滤，缩进并带 cs-inherited', async () => {
  const panel = await mount({
    setupPayload: readySetup, statusPayload,
    docsPayload: {
      ok: true,
      identity: { ...baseIdentity, source: 'pane-request+catalog', trusted: true },
      documents: [
        // 标题以 " · 子智能体" 结尾的归属：靠标题后缀识别。
        { sessionId: 's1', host: 'wpp', documentName: 'child-owned.docx', documentKey: '/tmp/child-owned.docx', claimedOwnership: 'other-thread', ownerThreadLabel: '主对话 · 子智能体' },
        // 带 subagent:true 标记的归属：靠字段识别。
        { sessionId: 's2', host: 'et', documentName: 'flagged.xlsx', documentKey: '/tmp/flagged.xlsx', claimedOwnership: 'other-thread', ownerThreadLabel: '主对话', subagent: true },
        // 普通未绑定文档：不应被打上继承标记。
        { sessionId: 's3', host: 'et', documentName: 'normal.xlsx', documentKey: '/tmp/normal.xlsx', claimedOwnership: 'unbound' },
      ],
    },
  });
  // 不过滤：三个文档行都还在。
  assert.ok(panel.text.includes('child-owned.docx'), '子智能体归属的文档不应被丢弃');
  assert.ok(panel.text.includes('flagged.xlsx'), 'subagent 标记的文档不应被丢弃');
  assert.ok(panel.text.includes('normal.xlsx'), '普通文档不应受影响');
  assert.match(panel.text, /绑定在：主对话 · 子智能体/, '归属标题应原样显示');
  // 两个继承条目各带一次 cs-inherited，普通行不带。
  assert.equal(panel.inheritedEls.length, 2, '子智能体条目应带 cs-inherited');
  for (const el of panel.inheritedEls) {
    assert.equal(el.props.style.paddingLeft, 14, '继承条目应有缩进');
  }
  const names = panel.inheritedEls.map((el) => (el.children || []).map((c) => collect(c).texts.join('')).join(''));
  assert.ok(names.some((t) => t.includes('child-owned.docx')), '标题后缀识别的条目要有标记');
  assert.ok(names.some((t) => t.includes('flagged.xlsx')), 'subagent 字段识别的条目要有标记');
  assert.ok(!names.some((t) => t.includes('normal.xlsx')), '普通条目不应被误标');
});

// ---------- 第二部分：paneRoutes 接口层透传 ----------

// 必须在 import paneRoutes（连带 bindTools/bindingStore）之前设好：落盘路径在模块顶层求值。
const runtimeRoot = await mkdtemp(join(tmpdir(), 'cs-pane-inherited-'));
process.env.WPS_CONNECTOR_RUNTIME_ROOT = runtimeRoot;
process.env.WPS_CONNECTOR_BINDINGS_PATH = join(runtimeRoot, 'bindings.json');
process.env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH = join(runtimeRoot, 'agents.json');
process.env.WPS_CONNECTOR_BRIDGE_URL = 'http://127.0.0.1:1';
process.env.OFFICE_CONNECTOR_BRIDGE_URL = 'https://localhost:1';

const { handlePaneFetch } = await import('../paneRoutes.js');

const ROOT = 'root-thread-1';
const CHILD = 'child-thread-1';
const fakeDshContext = {
  workspaceRegistry: { list: () => [{ id: 'project-1', title: '测试项目', path: '/tmp/project-1', sessionIds: [ROOT] }] },
  sessionController: { list: async () => ({ items: [
    { sessionId: ROOT, projections: { values: { title: '主对话' } } },
    { sessionId: CHILD, origin: 'subagent', parentSessionId: ROOT, projections: { values: { title: '子' } } },
  ] }) },
};

async function postDocuments(threadId) {
  const request = new Request('http://127.0.0.1/api/connector/pane/documents', {
    method: 'POST', body: JSON.stringify({ threadId }),
  });
  const response = await handlePaneFetch(request, { dshContext: fakeDshContext });
  assert.equal(response.status, 200, '/pane/documents 应返回 200');
  return response.json();
}

console.log('paneRoutes 接口层');

await testCase('paneRoutes：子智能体的 /pane/documents 响应 identity 带四个继承字段', async () => {
  const payload = await postDocuments(CHILD);
  const identity = payload.identity;
  assert.ok(identity, '响应应带 identity');
  assert.equal(identity.inherited, true);
  assert.equal(identity.actingThreadId, CHILD);
  assert.equal(identity.rootThreadId, ROOT);
  assert.equal(identity.delegationDepth, 1);
  // 绑定按根对话的身份走：threadId 是根对话号。
  assert.equal(identity.threadId, ROOT);
});

await testCase('paneRoutes：根对话的响应不多出 inherited:true', async () => {
  const payload = await postDocuments(ROOT);
  const identity = payload.identity;
  assert.ok(identity, '响应应带 identity');
  assert.equal(identity.threadId, ROOT);
  assert.ok(!('inherited' in identity) || identity.inherited === undefined || identity.inherited === false,
    '根对话响应不应带 inherited:true');
});

try {
  await rm(runtimeRoot, { recursive: true, force: true });
} catch (_) { /* 临时目录尽力清 */ }

console.log(`\n${failures.length ? '有失败' : '全部通过'}（${passed} 项）`);
process.exit(failures.length ? 1 : 0);
