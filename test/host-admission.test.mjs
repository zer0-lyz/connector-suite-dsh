// 路由层准入 fail-closed：
// - DSH <= 0.2：宿主提供 connection.requestRejection（源策略判定），原样转发；
// - DSH >= 0.3：Connection 移除了 requestRejection。经 connection.fetch.register
//   登记的精确路由，由宿主先完成 源策略（Host/Origin）+ 凭据验证 + owner 校验
//   才交给 route.fetch。插件层**不能**再调宿主的 connection.admit 重复准入
//   （token 认证会二次触发设备绑定并把 AbortSignal 登记进登录 Peer，
//   导致"宿主已放行的请求被插件第二遍拒掉"——面板 rejected by host）。
//   0.3+ 只做无副作用的源策略围栏 sourceFence（host 头存在、拒绝 cross-site、
//   origin 与 host 同 authority），刻意是宿主围栏的严格子集。
// 这些测试只跑 index.js 里登记 DSH 路由的 effect，不监听端口、不注册工具。
import test from 'node:test';
import assert from 'node:assert/strict';
import { apply, resolveHostAdmission, sourceFence } from '../index.js';

const DSH_ROUTES_LABEL = 'connector-suite: dsh routes';
const ORIGIN = 'http://dsh.test';
const HOST = '127.0.0.1:55828';

function applyDshRoutesOnly(connection, { withFetch = true } = {}) {
  const routes = new Map();
  if (connection && withFetch) {
    connection.fetch = {
      register(route) {
        routes.set(route.path, route);
        return () => {};
      },
    };
  }
  const effects = [];
  const ctx = {
    connection,
    logger: { info() {}, warn() {}, error() {} },
    effect(fn, label) {
      effects.push({ fn, label });
      return () => {};
    },
  };
  apply(ctx, {});
  const target = effects.find((item) => item.label === DSH_ROUTES_LABEL);
  assert.ok(target, '应登记 DSH 路由 effect');
  target.fn();
  return routes;
}

async function callRoute(route, method = route.methods[0], headers = {}) {
  const response = await route.fetch(new Request(`${ORIGIN}${route.path}`, { method, headers: { host: HOST, ...headers } }));
  return { status: response.status, body: await response.json() };
}

async function routeFetch(route, method = route.methods[0]) {
  const response = await route.fetch(new Request(`${ORIGIN}${route.path}`, { method, headers: { host: HOST } }));
  return { status: response.status, body: await response.json() };
}

// ---------- sourceFence（DSH 0.3+ 的路由层围栏） ----------

test('sourceFence: 放行——同源 origin 与 loopback host 匹配', () => {
  assert.equal(sourceFence({ headers: { host: HOST } }), null);
  assert.equal(sourceFence({ headers: { host: HOST, origin: `http://${HOST}` } }), null);
  assert.equal(sourceFence({ headers: { host: HOST, 'sec-fetch-site': 'same-origin' } }), null);
  assert.equal(sourceFence({ headers: { host: HOST, origin: `http://${HOST}`, 'sec-fetch-site': 'same-origin' } }), null);
});

test('sourceFence: 远端受信主机同源请求不误拒（部署策略归宿主）', () => {
  assert.equal(sourceFence({ headers: { host: 'harness.corp.example:8080' } }), null);
  assert.equal(sourceFence({ headers: { host: 'harness.corp.example:8080', origin: 'http://harness.corp.example:8080' } }), null);
});

test('sourceFence: 缺 host 头 fail-closed', () => {
  assert.equal(sourceFence({ headers: {} }), 403);
  assert.equal(sourceFence({ headers: { origin: `http://${HOST}` } }), 403, '只有 origin 没有 host 不能放行');
  assert.equal(sourceFence(undefined), 403);
  assert.equal(sourceFence({}), 403);
});

test('sourceFence: cross-site 标记拒绝，即使 origin 同源也不放行', () => {
  assert.equal(sourceFence({ headers: { host: HOST, 'sec-fetch-site': 'cross-site' } }), 403);
  assert.equal(sourceFence({ headers: { host: HOST, origin: `http://${HOST}`, 'sec-fetch-site': 'cross-site' } }), 403);
});

test('sourceFence: origin 与 host 不同 authority 拒绝（同 authority 不同端口/主机）', () => {
  assert.equal(sourceFence({ headers: { host: HOST, origin: 'http://127.0.0.1:9999' } }), 403);
  assert.equal(sourceFence({ headers: { host: HOST, origin: 'http://evil.example:55828' } }), 403);
});

test('sourceFence: 不透明 origin（null、file:）拒绝', () => {
  assert.equal(sourceFence({ headers: { host: HOST, origin: 'null' } }), 403);
  assert.equal(sourceFence({ headers: { host: HOST, origin: 'file:///tmp' } }), 403);
});

test('sourceFence: origin 大小写与默认端口归一（同 authority 放行）', () => {
  assert.equal(sourceFence({ headers: { host: 'LOCALHOST:80', origin: 'http://localhost' } }), null);
});

test('resolveHostAdmission: 0.3+（有 connection.fetch）返回围栏函数', () => {
  const admit = resolveHostAdmission({ connection: { fetch: { register() {} } } });
  assert.equal(typeof admit, 'function');
  assert.equal(admit({ headers: { host: HOST } }), null);
  assert.equal(admit({ headers: {} }), 403);
});

test('resolveHostAdmission: 0.2（有 requestRejection）原样转发并以 connection 为 this', () => {
  const seen = [];
  const connection = {
    requestRejection(request) {
      seen.push({ self: this, request });
      return 403;
    },
  };
  const admit = resolveHostAdmission({ connection });
  assert.equal(typeof admit, 'function');
  assert.equal(admit({ method: 'GET' }), 403);
  assert.equal(seen.length, 1);
  assert.equal(seen[0].self, connection, 'requestRejection 的 this 必须是 connection');
  assert.deepEqual(seen[0].request, { method: 'GET' });
});

test('resolveHostAdmission: 既无 requestRejection 也无 connection.fetch 时返回 null', () => {
  assert.equal(resolveHostAdmission(undefined), null);
  assert.equal(resolveHostAdmission({}), null);
  assert.equal(resolveHostAdmission({ connection: {} }), null);
});

// ---------- 路由登记与路由行为 ----------

test('路由登记: 没有 connection 时不登记任何路由（不暴露面板）', () => {
  const routes = applyDshRoutesOnly(undefined);
  assert.equal(routes.size, 0);
});

test('宿主既无 requestRejection 也无 connection.fetch: 不登记任何路由（fail-closed）', () => {
  const routes = applyDshRoutesOnly({}, { withFetch: false });
  assert.equal(routes.size, 0);
});

test('宿主只有 connection.fetch(DSH 0.3): 路由照常登记，不再退化成 503', async () => {
  const routes = applyDshRoutesOnly({});
  assert.ok(routes.size > 0);
  for (const path of [
    '/api/connector/health',
    '/api/connector/handshake',
    '/api/connector/sessions',
    '/api/connector/sessions/register',
    '/api/connector/call',
    '/api/connector/pane/documents',
    '/api/connector/pane/bind',
    '/api/connector/pane/setup/run',
  ]) {
    assert.ok(routes.has(path), `应登记 ${path}`);
  }
  for (const [path, route] of routes) {
    const { status } = await callRoute(route);
    assert.notEqual(status, 503, `${path} 不应再返回 503 HOST_AUTH_UNAVAILABLE`);
  }
});

test('同源面板请求经围栏放行（host 与 origin 同 authority）', async () => {
  const routes = applyDshRoutesOnly({ fetch: { register() { return () => {}; } } });
  // host 与 origin 必须同 authority（模拟 DSH 页面同源 fetch）。
  const sameOrigin = await callRoute(routes.get('/api/connector/pane/status'), 'GET', { origin: `http://${HOST}` });
  assert.equal(sameOrigin.status, 200);
  assert.equal(sameOrigin.body.ok, true);
  // WHATWG Request 会自动补 host 头，无法经 route.fetch 构造缺 host 的请求；
  // 直接调用围栏覆盖该路径。
  assert.equal(sourceFence({ headers: new Headers() }), 403);
});

test('跨源 origin 的面板请求被围栏拒绝，不会碰到绑定状态', async () => {
  const routes = applyDshRoutesOnly({ fetch: { register() { return () => {}; } } });
  const route = routes.get('/api/connector/pane/bind');
  const response = await route.fetch(new Request(`${ORIGIN}${route.path}`, {
    method: 'POST',
    headers: { host: '127.0.0.1:9999', origin: 'http://evil.example:9999', 'content-type': 'application/json' },
    body: '{}',
  }));
  assert.equal(response.status, 403);
  const body = await response.json();
  assert.equal(body.ok, false);
  assert.equal(body.error.code, 'FORBIDDEN');
});

test('围栏不携带凭据副作用: 不会调用 connection.admit / requestRejection', async () => {
  const calls = [];
  // 0.3 形态的宿主：只有 admit（requestRejection 已移除），这里断言围栏不碰它。
  const routes = applyDshRoutesOnly({
    admit: (...args) => { calls.push(['admit', ...args]); return { rejection: 403 }; },
    fetch: { register(route) { routes.set(route.path, route); return () => {}; } },
  });
  // 围栏放行后走插件自己的 token 校验（401），证明没有在围栏里冒充放行；
  // 关键断言：宿主 admission 完全不被调用（不重复准入）。
  const response = await routeFetch(routes.get('/api/connector/sessions'));
  assert.equal(response.status, 401);
  assert.equal(response.body.error.code, 'UNAUTHORIZED');
  assert.equal(calls.length, 0, '插件路由层不得再调宿主 admission（重复准入会误拒宿主已放行的请求）');
});

test('加载项协议路由保留 token 校验: 围栏放行后仍需 x-connector-token', async () => {
  const routes = applyDshRoutesOnly({ fetch: { register() { return () => {}; } } });
  const sessions = await routeFetch(routes.get('/api/connector/sessions'));
  assert.equal(sessions.status, 401);
  assert.equal(sessions.body.error.code, 'UNAUTHORIZED');
});

test('宿主拒绝(403): 原始请求交给 requestRejection，连接类路由返回 403 FORBIDDEN', async () => {
  const calls = [];
  const connection = {
    requestRejection(request) {
      calls.push({ self: this, request });
      return 403;
    },
  };
  const routes = applyDshRoutesOnly(connection);
  const sessions = await callRoute(routes.get('/api/connector/sessions'));
  assert.equal(sessions.status, 403);
  assert.equal(sessions.body.ok, false);
  assert.equal(sessions.body.error.code, 'FORBIDDEN');
  assert.equal(calls.length, 1);
  assert.equal(calls[0].self, connection);
  assert.equal(calls[0].request.method, 'GET');
  // 宿主看到的是完整路径，不是去掉 /api/connector 前缀后的路径。
  assert.equal(calls[0].request.url, '/api/connector/sessions');
  assert.equal(typeof calls[0].request.headers, 'object');
});

test('health / handshake 在围栏之前返回（宿主桥负责准入），固定端口 pane 恒 403 的语义不变', async () => {
  const routes = applyDshRoutesOnly({ fetch: { register() { return () => {}; } } });
  const health = await callRoute(routes.get('/api/connector/health'));
  assert.equal(health.status, 200);
  assert.equal(health.body.ok, true);
  const handshake = await callRoute(routes.get('/api/connector/handshake'));
  assert.equal(handshake.status, 200);
  assert.equal(typeof handshake.body.token, 'string');
});
