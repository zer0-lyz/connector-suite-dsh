import { test } from 'node:test';
import assert from 'node:assert/strict';
import { trustedDocumentIdentity, agentStateKey } from '../bindingStore.js';

const UUID = 'a1b2c3d4-e5f6-4789-abcd-0123456789ab';
const runtimeKey = (host) => `${host}::runtime-${UUID}`;

// main.js:815-829 的真实产物：runtimeKey 带一层宿主前缀，documentKey 再拼一层。
function unsaved(host, { doublePrefix = true, sessionId = 'S' } = {}) {
  const rk = runtimeKey(host);
  return {
    host,
    sessionId,
    documentKey: doublePrefix ? `${host}::${rk}` : rk,
    documentIdentity: { runtimeKey: rk },
  };
}

test('未保存文档（加载项真实产物，双层宿主前缀）可以绑定', () => {
  const id = trustedDocumentIdentity(unsaved('wpp'));
  assert.deepEqual(id, { host: 'wpp', documentKey: `runtime-${UUID}`, sessionId: 'S' });
});

test('et 与 wpp 的未保存文档都能绑定', () => {
  for (const host of ['et', 'wpp', 'excel', 'word']) {
    const id = trustedDocumentIdentity(unsaved(host));
    assert.equal(id?.host, host);
    assert.equal(id?.documentKey, `runtime-${UUID}`);
  }
});

test('单层前缀与无前缀的同一文档得到同一个状态键', () => {
  const double = agentStateKey(unsaved('wpp', { doublePrefix: true }), 'deepseek');
  const single = agentStateKey(unsaved('wpp', { doublePrefix: false }), 'deepseek');
  const bare = agentStateKey(
    { host: 'wpp', sessionId: 'S', documentKey: `runtime-${UUID}`, documentIdentity: { runtimeKey: `runtime-${UUID}` } },
    'deepseek',
  );
  assert.equal(double, single);
  assert.equal(single, bare);
});

test('已保存文档（绝对路径 / 网址）行为不变', () => {
  assert.deepEqual(
    trustedDocumentIdentity({ host: 'wpp', sessionId: 'S', documentKey: '/Users/example-user/a.docx', documentIdentity: { fullPath: '/Users/example-user/a.docx' } }),
    { host: 'wpp', documentKey: '/Users/example-user/a.docx', sessionId: 'S' },
  );
  assert.deepEqual(
    trustedDocumentIdentity({ host: 'word', sessionId: 'S', documentKey: 'https://x/y.docx', documentIdentity: { url: 'https://x/y.docx' } }),
    { host: 'word', documentKey: 'https://x/y.docx', sessionId: 'S' },
  );
  // Windows 盘符与 UNC 路径仍然算路径。
  assert.equal(trustedDocumentIdentity({ host: 'excel', sessionId: 'S', documentKey: 'C:\\a.xlsx' })?.documentKey, 'C:\\a.xlsx');
  assert.equal(trustedDocumentIdentity({ host: 'excel', sessionId: 'S', documentKey: '\\\\srv\\a.xlsx' })?.documentKey, '\\\\srv\\a.xlsx');
});

test('不可靠身份仍然被拒绝', () => {
  const reject = [
    ['只有文档名', { host: 'wpp', sessionId: 'S', documentKey: '预算表', documentIdentity: {} }],
    ['runtime 与声明不一致', { host: 'wpp', sessionId: 'S', documentKey: `wpp::runtime-${UUID}`, documentIdentity: { runtimeKey: 'wpp::runtime-OTHER' } }],
    ['伪造 runtime（未声明）', { host: 'wpp', sessionId: 'S', documentKey: 'runtime-evil', documentIdentity: {} }],
    ['宿主段后只剩空串', { host: 'wpp', sessionId: 'S', documentKey: 'wpp::', documentIdentity: { runtimeKey: 'wpp::' } }],
    ['未知宿主', { host: 'weird', sessionId: 'S', documentKey: '/a.docx', documentIdentity: {} }],
    ['缺 sessionId', { host: 'wpp', documentKey: '/a.docx', documentIdentity: {} }],
    ['空 documentKey', { host: 'wpp', sessionId: 'S', documentKey: '   ', documentIdentity: {} }],
  ];
  for (const [label, session] of reject) {
    assert.equal(trustedDocumentIdentity(session), null, `${label} 不应被信任`);
    assert.equal(agentStateKey(session, 'deepseek'), '', `${label} 不应产生状态键`);
  }
});

test('带宿主前缀的已保存路径不会被误剥', () => {
  // 前缀只应剥掉形如 et::/wpp:: 的宿主段，路径本身保持原样。
  assert.equal(
    trustedDocumentIdentity({ host: 'et', sessionId: 'S', documentKey: 'et::/Users/example-user/a.xlsx' })?.documentKey,
    '/Users/example-user/a.xlsx',
  );
  // 路径中含 "::" 的普通文件名不应被截断（只剥开头的宿主段）。
  assert.equal(
    trustedDocumentIdentity({ host: 'et', sessionId: 'S', documentKey: '/Users/example-user/a::b.xlsx' })?.documentKey,
    '/Users/example-user/a::b.xlsx',
  );
});
