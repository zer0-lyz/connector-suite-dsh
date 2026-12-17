import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

// Word 只读范围与校验范围护栏：
//   1) fields 必须在 load 阶段生效（只读文本时不得从宿主拉样式/字体/段落属性）；
//   2) 邻段上界必须用文档总数，而不是当前窗口长度；
//   3) 边框末验只在本次真的请求了边框时才重读表集合，且表消失时必须报错，
//      绝不能回退到写前的旧表代理。
// 红测复现：把 WORD_SCOPE_TASKPANE 指向基线实现（git show HEAD:assets/office-addin/taskpane.js）。

const here = path.dirname(fileURLToPath(import.meta.url));
const TASKPANE_PATH = process.env.WORD_SCOPE_TASKPANE
  ? path.resolve(process.env.WORD_SCOPE_TASKPANE)
  : path.resolve(here, '../assets/office-addin/taskpane.js');
const SOURCE = fs.readFileSync(TASKPANE_PATH, 'utf8');

function loadApi() {
  const sandbox = {
    document: { getElementById: () => null, addEventListener: () => undefined },
    localStorage: { getItem: () => null, setItem() {}, removeItem() {} },
    location: { origin: 'https://localhost:40261' },
    Office: {
      onReady: () => undefined,
      HostType: { Excel: 'Excel', Word: 'Word' },
      addin: { showAsTaskpane: () => undefined },
      context: { document: { settings: null } },
      StartupBehavior: { load: () => undefined },
      AsyncResultStatus: { Succeeded: 'Succeeded' },
    },
    Word: {},
    Excel: {},
    fetch: async () => { throw new Error('network disabled in test'); },
    console: { error() {}, warn() {}, log() {} },
    setTimeout,
    clearTimeout,
    setInterval,
    clearInterval,
    crypto: { randomUUID: () => 'uuid' },
  };
  const context = vm.createContext(sandbox);
  vm.runInContext(SOURCE, context, { filename: 'taskpane.js' });
  // 基线实现里没有这些新函数：缺失时置 null，让每条用例各自因行为不符而失败，
  // 而不是整份文件在装载阶段就抛 ReferenceError。
  vm.runInContext(
    'globalThis.__api = {'
      + ' loadWordParagraphStructures: typeof loadWordParagraphStructures === "function" ? loadWordParagraphStructures : null,'
      + ' buildParagraphTargetIndexes: typeof buildParagraphTargetIndexes === "function" ? buildParagraphTargetIndexes : null,'
      + ' resolveWordParagraphFieldPlan: typeof resolveWordParagraphFieldPlan === "function" ? resolveWordParagraphFieldPlan : null,'
      + ' verifyWordTableBorderResults: typeof verifyWordTableBorderResults === "function" ? verifyWordTableBorderResults : null,'
      + ' };',
    context,
  );
  return sandbox.__api;
}

function paragraphHost(texts) {
  const loads = [];
  let syncs = 0;
  const items = texts.map((text) => ({
    text,
    load(props) { loads.push({ kind: 'paragraph', props }); },
    getRange() {
      return { font: { load(props) { loads.push({ kind: 'font', props }); } } };
    },
  }));
  const paragraphs = {
    items,
    load(props) { loads.push({ kind: 'collection', props }); },
  };
  const context = {
    document: { body: { paragraphs }, getSelection: () => ({ paragraphs }) },
    async sync() { syncs += 1; },
  };
  const propertyLoads = () => loads
    .filter((entry) => entry.kind !== 'collection')
    .flatMap((entry) => (Array.isArray(entry.props) ? entry.props : [entry.props]))
    .map((value) => String(value));
  return { context, loads, propertyLoads, syncCount: () => syncs };
}

// vm 里的对象/数组原型与测试 realm 不同，deepStrictEqual 会因原型不同而失败：先做一次 JSON 往返。
function plain(value) {
  return JSON.parse(JSON.stringify(value));
}

test('a text-only read never pulls style, paragraph or font properties from the host', async () => {
  const api = loadApi();
  const host = paragraphHost(['第一章 总则', '正文一', '正文二']);
  const result = await api.loadWordParagraphStructures(host.context, { mode: 'full', fields: ['text'] });
  assert.equal(result.structures.length, 3);
  const loaded = host.propertyLoads();
  const forbidden = loaded.filter((prop) => /style|alignment|indent|spacing|keepwith|keepTogether|font/i.test(prop));
  assert.deepEqual(forbidden, [], `text-only read must not load formatting: ${JSON.stringify(loaded)}`);
  assert.equal(host.loads.filter((entry) => entry.kind === 'font').length, 0);
});

test('an unrestricted read still loads style, paragraph and font properties', async () => {
  const api = loadApi();
  const host = paragraphHost(['第一章 总则', '正文一']);
  await api.loadWordParagraphStructures(host.context, { mode: 'full' });
  const loaded = host.propertyLoads().join(',');
  assert.match(loaded, /style/);
  assert.match(loaded, /alignment/);
  assert.equal(host.loads.filter((entry) => entry.kind === 'font').length, 2, 'one font load per selected paragraph');
});

test('the field plan maps requested field groups to the load stage', () => {
  const api = loadApi();
  assert.deepEqual(plain(api.resolveWordParagraphFieldPlan(['text'])), { style: false, font: false, paragraph: false });
  assert.deepEqual(plain(api.resolveWordParagraphFieldPlan(['font.size'])), { style: false, font: true, paragraph: false });
  assert.deepEqual(plain(api.resolveWordParagraphFieldPlan(['paragraph.alignment'])), { style: false, font: false, paragraph: true });
  const full = api.resolveWordParagraphFieldPlan(undefined);
  assert.equal(full.style, true);
  assert.equal(full.font, true);
  assert.equal(full.paragraph, true);
});

test('neighbour paragraphs are bounded by the document total, not the window length', () => {
  const api = loadApi();
  const structures = [{ index: 4, text: '第一章 总则', role: 'heading' }];
  const indexes = api.buildParagraphTargetIndexes(structures, { headingText: '第一章', includeFollowingParagraphs: 3, totalCount: 10 });
  assert.deepEqual(plain(indexes), [4, 5, 6, 7]);
});

test('neighbour paragraphs stay inside the document when totalCount is smaller than the window', () => {
  const api = loadApi();
  const structures = [{ index: 1, text: '第一章 总则', role: 'heading' }];
  const indexes = api.buildParagraphTargetIndexes(structures, { headingText: '第一章', includeFollowingParagraphs: 5, totalCount: 3 });
  assert.deepEqual(plain(indexes), [1, 2]);
});

test('border verification does not touch the host when no border was requested', async () => {
  const api = loadApi();
  let reads = 0;
  const context = {
    document: {
      body: {
        get tables() {
          reads += 1;
          return { load() { reads += 1; }, items: [] };
        },
      },
    },
    async sync() { reads += 1; },
  };
  await api.verifyWordTableBorderResults(context, [{ tableIndex: 0, applied: ['font'], attemptedButUnverified: [] }], []);
  assert.equal(reads, 0, 'no border request means no table collection reload');
});

test('border verification fails loudly when the table disappeared instead of using the pre-write proxy', async () => {
  const api = loadApi();
  const context = {
    document: { body: { tables: { load() {}, items: [] } } },
    async sync() {},
  };
  const results = [{
    tableIndex: 0,
    applied: [],
    attemptedButUnverified: ['borders'],
    borderVerification: { requested: { style: 'solid' }, attempt: 1, pending: true },
  }];
  await assert.rejects(
    () => api.verifyWordTableBorderResults(context, results, []),
    (error) => {
      assert.equal(error.code, 'WORD_TABLE_TARGET_NOT_FOUND');
      assert.match(error.message, /was not found after re-resolving/);
      return true;
    },
  );
});
