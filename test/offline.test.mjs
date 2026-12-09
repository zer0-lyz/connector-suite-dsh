// 离线测试：不依赖 DSH，直接验证接口处理逻辑和固定端口。
// 运行：node test/offline.test.mjs
import assert from 'node:assert/strict';
import { handleConnectorFetch, listenFixedPort, resetToken, ROUTE_PREFIX } from '../routes.js';

let passed = 0;
async function test(name, fn) {
  try { await fn(); passed += 1; console.log(`  通过  ${name}`); }
  catch (error) { console.log(`  失败  ${name}`); console.log(`        ${error.message}`); process.exitCode = 1; }
}

const ORIGIN = 'http://127.0.0.1:63679';
const get = (path, headers = {}) => handleConnectorFetch(new Request(ORIGIN + path, { headers }), { origin: ORIGIN });

console.log('接口逻辑');

await test('健康检查不需要标识', async () => {
  const res = await get(`${ROUTE_PREFIX}/health`);
  assert.equal(res.status, 200);
  const body = await res.json();
  assert.equal(body.ok, true);
  assert.equal(body.origin, ORIGIN);
});

await test('握手返回标识', async () => {
  const body = await (await get(`${ROUTE_PREFIX}/handshake`)).json();
  assert.match(body.token, /^[0-9a-f]{48}$/);
});

await test('不带标识访问 ping 被拒绝（401）', async () => {
  const res = await get(`${ROUTE_PREFIX}/ping`);
  assert.equal(res.status, 401);
});

await test('带正确标识访问 ping 成功', async () => {
  const { token } = await (await get(`${ROUTE_PREFIX}/handshake`)).json();
  const res = await get(`${ROUTE_PREFIX}/ping`, { 'x-connector-token': token });
  assert.equal(res.status, 200);
  assert.equal((await res.json()).via, 'dsh');
});

await test('标识重置后旧标识失效', async () => {
  const { token } = await (await get(`${ROUTE_PREFIX}/handshake`)).json();
  resetToken();
  const res = await get(`${ROUTE_PREFIX}/ping`, { 'x-connector-token': token });
  assert.equal(res.status, 401);
});

await test('跨站请求被拒绝（403）', async () => {
  const res = await get(`${ROUTE_PREFIX}/handshake`, { 'sec-fetch-site': 'cross-site' });
  assert.equal(res.status, 403);
});

await test('宿主安全检查可以拒绝请求', async () => {
  const res = await handleConnectorFetch(new Request(ORIGIN + ROUTE_PREFIX + '/health'), { admit: () => 401 });
  assert.equal(res.status, 401);
});

await test('echo 带标识时回显内容', async () => {
  const { token } = await (await get(`${ROUTE_PREFIX}/handshake`)).json();
  const res = await handleConnectorFetch(new Request(ORIGIN + ROUTE_PREFIX + '/echo', { method: 'POST', headers: { 'x-connector-token': token }, body: JSON.stringify({ a: 1 }) }), {});
  assert.deepEqual((await res.json()).echo, { a: 1 });
});

await test('不存在的接口返回 404', async () => {
  assert.equal((await get(ROUTE_PREFIX + '/nothing')).status, 404);
});

console.log('固定端口');
const PORT = 40261;
const close = await listenFixedPort(PORT);

await test('固定端口健康检查', async () => {
  const body = await (await fetch(`http://127.0.0.1:${PORT}${ROUTE_PREFIX}/health`)).json();
  assert.equal(body.ok, true);
  assert.equal(body.origin, null);
});

await test('固定端口握手后 ping 标明走的是 fixed-port', async () => {
  const { token } = await (await fetch(`http://127.0.0.1:${PORT}${ROUTE_PREFIX}/handshake`)).json();
  const res = await fetch(`http://127.0.0.1:${PORT}${ROUTE_PREFIX}/ping`, { headers: { 'x-connector-token': token } });
  assert.equal(res.status, 200);
  assert.equal((await res.json()).via, 'fixed-port');
});

await test('固定端口 POST 请求体能读到', async () => {
  const { token } = await (await fetch(`http://127.0.0.1:${PORT}${ROUTE_PREFIX}/handshake`)).json();
  const res = await fetch(`http://127.0.0.1:${PORT}${ROUTE_PREFIX}/echo`, { method: 'POST', headers: { 'x-connector-token': token }, body: JSON.stringify({ hello: 'world' }) });
  assert.deepEqual((await res.json()).echo, { hello: 'world' });
});

await test('固定端口不带标识被拒绝', async () => {
  assert.equal((await fetch(`http://127.0.0.1:${PORT}${ROUTE_PREFIX}/ping`)).status, 401);
});

await close();
await test('关闭后端口释放', async () => {
  await assert.rejects(fetch(`http://127.0.0.1:${PORT}${ROUTE_PREFIX}/health`));
});

console.log(`\n结果：${passed} 项通过${process.exitCode ? '，有失败项' : ''}`);
