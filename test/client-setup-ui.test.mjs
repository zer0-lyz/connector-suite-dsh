// 面板「本机配置」这一块的界面回归：不依赖 DSH 宿主、不起端口、不碰本机真实文件。
//
// client.js 是宿主模块加载器里的 factory，没有导出内部组件。这里用一个极小的 React 替身
// （createElement 产出普通对象 + 可重渲染的 useState）把面板渲染成树，再去树上找文字和按钮。
// 关注的是「用户看到什么、能点什么」，不是样式。
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const here = dirname(fileURLToPath(import.meta.url));
const clientSource = await readFile(join(here, '..', 'client.js'), 'utf8');

// 用 data: URL 求值，避开 ESM 模块缓存，也不需要往全局塞 window/document。
let captured = null;
const dataUrl = 'data:text/javascript;base64,' + Buffer.from(
  `globalThis.window = { __ModuleLoader__: { load: (m) => { globalThis.__csClient = m; } } };\n${clientSource}`,
  'utf8',
).toString('base64');
await import(dataUrl);
captured = globalThis.__csClient;
assert.ok(captured && typeof captured.factory === 'function', 'client.js 应当通过 __ModuleLoader__.load 交出 factory');

// ---------- 极小 React 替身 ----------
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
      // React 把子节点同时放进 props.children，类组件（如 ErrorBoundary）就是靠 this.props.children 渲染的。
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
      // 组件函数体（useState / useEffect）只有在展开子节点时才会真的执行，
      // 所以 render 必须把整棵树展开到位，否则 effect 收集不到，界面停在初始态。
      const tree = expand(component(props || {}));
      const effects = pendingEffects.slice();
      return { tree, effects };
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
  // 只走 node.children：props.children 是同一批子节点（给类组件渲染用），两边都走会重复计数。
  (node.children || []).forEach((child) => collect(child, out));
  return out;
}

// refresh 里是好几段串行 await（fetch → json → 下一个 fetch），每次 await 都要让出微任务队列，
// 所以这里要多排几轮，否则渲染停在「尚未取得状态」上，断言看到的不是最终界面。
const settle = async () => { for (let i = 0; i < 200; i += 1) await Promise.resolve(); };

/**
 * 把面板跑到稳定：渲染 → 跑 effect → 等异步（refresh 里的 fetch）→ 状态变了就再来一轮。
 * 返回最后一棵树和用来点按钮的 find/click。
 */
async function mount({ setupPayload, statusPayload, calls = [] }) {
  const runtime = createRuntime();
  const require = (name) => {
    if (name === 'react') return runtime.React;
    throw new Error('测试里不该 require ' + name);
  };
  const mod = captured.factory(require);

  globalThis.fetch = async (url, init) => {
    const path = String(url);
    calls.push({ path, method: (init && init.method) || 'GET', body: init && init.body ? JSON.parse(init.body) : null });
    const payload = path.endsWith('/pane/setup/check') ? setupPayload : statusPayload;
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
    out,
    calls,
    text: out.texts.join('\n'),
    buttons: out.elements.filter((el) => el.type === 'button'),
    async click(label) {
      const target = out.elements.find((el) => el.type === 'button'
        && (el.children.join('') === label || String(el.props.title || '') === label));
      assert.ok(target, `面板上应当有「${label}」按钮；实际按钮：${out.elements.filter((e) => e.type === 'button').map((e) => e.children.join('') || e.props.title).join(' / ')}`);
      target.props.onClick();
      // 点完之后状态变了，要重渲染才能看到新界面。
      for (let round = 0; round < 6; round += 1) {
        await settle();
        const rendered = runtime.render(Panel, {});
        const next = collect(rendered.tree);
        if (next.texts.join('\n') === out.texts.join('\n')) break;
        out.texts = next.texts;
        out.elements = next.elements;
      }
      return out;
    },
  };
}

const THUMB = 'AABBCCDDEEFF00112233445566778899AABBCCDD';
const statusPayload = { ok: true, version: '0.3.9', bridges: [] };

const untrustedSetup = (certificate) => ({
  ok: true,
  ready: false,
  certificate: { state: 'untrusted', reason: '系统尚未信任该证书', ok: false, needsTrust: true, ...certificate },
  office: { installed: 2, total: 2, ok: true },
  wps: { registered: true, ok: true, loaded: { wps: true, et: true }, needsRestart: false },
});

let passed = 0;
const failures = [];
async function test(name, fn) {
  try { await fn(); passed += 1; console.log(`  ✓ ${name}`); }
  catch (error) { failures.push(name); console.log(`  ✗ ${name}\n    ${error?.message || error}`); }
}

console.log('证书未信任时的界面');

await test('把根证书指纹分组显示出来，供用户核验', async () => {
  const panel = await mount({ setupPayload: untrustedSetup({ rootThumbprint: THUMB }), statusPayload });
  assert.match(panel.text, /根证书还没被系统信任/);
  // 4 位一组，肉眼可比对；提交给后端的仍是原样 40 位串（下面单独验）。
  assert.ok(panel.text.includes('AABB CCDD EEFF 0011 2233 4455 6677 8899 AABB CCDD'), '指纹应按 4 位一组展示');
  assert.ok(panel.buttons.some((b) => b.children.join('') === '我已核验指纹'), '应给出「我已核验指纹」入口');
  // 还没核验时不能直接写根存储。
  assert.ok(!panel.buttons.some((b) => b.children.join('') === '确认信任'), '未核验前不应出现「确认信任」');
});

await test('核验后要再明确确认一次，确认时原样回传指纹', async () => {
  const calls = [];
  const panel = await mount({ setupPayload: untrustedSetup({ rootThumbprint: THUMB }), statusPayload, calls });
  await panel.click('我已核验指纹');
  assert.ok(panel.out.elements.some((el) => el.type === 'button' && el.children.join('') === '确认信任'), '核验后应出现「确认信任」');
  assert.ok(panel.out.elements.some((el) => el.type === 'button' && el.children.join('') === '取消'), '应能取消');
  const trustPayload = { ...untrustedSetup({ rootThumbprint: THUMB, ok: true, state: 'ready', needsTrust: false }), summary: undefined };
  globalThis.fetch = async (url, init) => {
    calls.push({ path: String(url), method: (init && init.method) || 'GET', body: init && init.body ? JSON.parse(init.body) : null });
    return { ok: true, status: 200, json: async () => (String(url).endsWith('/pane/setup/trust') ? { ok: true, alreadyTrusted: false, summary: trustPayload } : trustPayload) };
  };
  await panel.click('确认信任');
  await settle();
  const trustCall = calls.find((c) => c.path.endsWith('/pane/setup/trust'));
  assert.ok(trustCall, '应当调用信任接口');
  assert.equal(trustCall.body.thumbprint, THUMB, '面板上给用户看的和提交给后端的必须是同一个 40 位串，不能被分组显示改写');
});

await test('拿不到指纹时不给一键信任按钮，并说清原因', async () => {
  const panel = await mount({ setupPayload: untrustedSetup({ rootThumbprint: null }), statusPayload });
  assert.ok(!panel.buttons.some((b) => b.children.join('') === '我已核验指纹'), '没有可核验的指纹就不该给按钮');
  assert.match(panel.text, /没拿到根证书指纹/);
  assert.match(panel.text, /系统尚未信任该证书/);
});

await test('证书未信任的说明不再要求管理员权限', async () => {
  const panel = await mount({ setupPayload: untrustedSetup({ rootThumbprint: THUMB }), statusPayload });
  // 文案要说的是「不需要管理员权限」——这个子串里本来就含「需要管理员权限」，
  // 所以不能直接禁掉该子串，只禁「不」字之外的那一处，否则把正确文案判成违规。
  assert.doesNotMatch(panel.text, /(?<!不)需要管理员权限/, '不应再出现要求管理员权限的说法');
  assert.match(panel.text, /不需要管理员权限/, '应明确说明只写当前用户存储');
  assert.match(panel.text, /核验指纹后可一键信任/);
});

console.log('WPS 已注册但未加载');

await test('说清是哪个进程没加载、要重启什么', async () => {
  const payload = {
    ok: true,
    ready: false,
    certificate: { state: 'ready', reason: null, ok: true, needsTrust: false, rootThumbprint: THUMB },
    office: { installed: 2, total: 2, ok: true },
    wps: { registered: true, ok: true, loaded: { wps: true, et: false }, needsRestart: true },
  };
  const panel = await mount({ setupPayload: payload, statusPayload });
  assert.match(panel.text, /表格组件这次没加载/);
  assert.match(panel.text, /et\.exe/);
  assert.match(panel.text, /重新打开/);
});

console.log('执行结果里的失败原因');

await test('监听重试失败与目标未就绪都要显示原话', async () => {
  // 执行结果由 /pane/setup/run 返回；这里让 check 先给未就绪，再单独验证 runResult 的展示。
  const panel = await mount({ setupPayload: untrustedSetup({ rootThumbprint: THUMB }), statusPayload });
  assert.ok(panel.buttons.some((b) => b.children.join('') === '一键配置'), '未就绪时应有「一键配置」');
  globalThis.fetch = async (url) => ({
    ok: true,
    status: 200,
    json: async () => (String(url).endsWith('/pane/setup/run')
      ? {
        ok: false,
        steps: [{ step: '证书', changed: true, ok: false, note: '写入 CurrentUser\\Root 失败' }],
        manual: ['certutil -user -addstore -f Root "C:\\\\cert.cer"'],
        httpsRetry: { ok: false, reason: 'EADDRINUSE' },
        officeTargetWarning: { ok: true, ready: false, message: '证书配置已变更，请重启插件或 DSH 后再检查。' },
        summary: untrustedSetup({ rootThumbprint: THUMB }),
      }
      : untrustedSetup({ rootThumbprint: THUMB })),
  });
  await panel.click('一键配置');
  await settle();
  assert.match(panel.out.texts.join('\n'), /写入 CurrentUser\\Root 失败/);
  assert.match(panel.out.texts.join('\n'), /EADDRINUSE/);
  assert.match(panel.out.texts.join('\n'), /请重启插件或 DSH/);
  assert.match(panel.out.texts.join('\n'), /certutil -user -addstore/);
});

console.log(`\n${failures.length ? '有失败' : '全部通过'}（${passed} 项）`);
process.exit(failures.length ? 1 : 0);
