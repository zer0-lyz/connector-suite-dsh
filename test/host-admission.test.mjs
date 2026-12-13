// 宿主准入 fail-closed：DSH 路由必须拿得到宿主的 requestRejection 才处理请求。
// 这些测试只跑 index.js 里登记 DSH 路由的 effect，不监听端口、不注册工具。
import test from 'node:test';
import assert from 'node:assert/strict';
import { apply, resolveHostAdmission, hostAuthUnavailableResponse } from '../index.js';

const DSH_ROUTES_LABEL = 'connector-suite: dsh routes';
const ORIGIN = 'http://dsh.test';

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

async function callRoute(route, method = route.methods[0]) {
  const response = await route.fetch(new Request(`${ORIGIN}${route.path}`, { method }));
  return { status: response.status, body: await response.json() };
}

test('resolveHostAdmission: 宿主没有提供 requestRejection 时返回 null', () => {
  assert.equal(resolveHostAdmission(undefined), null);
  assert.equal(resolveHostAdmission({}), null);
  assert.equal(resolveHostAdmission({ connection: {} }), null);
  assert.equal(resolveHostAdmission({ connection: { requestRejection: 'yes' } }), null);
});

test('resolveHostAdmission: DSH 0.3 只有 connection.fetch 时直接放行（宿主已在载体层鉴权）', () => {
  const admit = resolveHostAdmission({ connection: { fetch: { register() {} } } });
  assert.equal(typeof admit, 'function');
  assert.equal(admit({ method: 'GET', headers: {} }), undefined);
});

test('resolveHostAdmission: 以 connection 为 this 调用宿主 requestRejection', () => {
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
  assert.equal(seen[0].self, connection);
  assert.deepEqual(seen[0].request, { method: 'GET' });
});

test('hostAuthUnavailableResponse: 503 + HOST_AUTH_UNAVAILABLE', async () => {
  const response = hostAuthUnavailableResponse();
  assert.equal(response.status, 503);
  assert.match(response.headers.get('content-type') || '', /application\/json/);
  assert.deepEqual(await response.json(), {
    ok: false,
    error: { code: 'HOST_AUTH_UNAVAILABLE', message: 'host security check unavailable' },
  });
});

test('ctx.connection 缺失: 登记 effect 不抛错，也没有路由被登记', () => {
  const routes = applyDshRoutesOnly(undefined);
  assert.equal(routes.size, 0);
});

test('宿主只有 connection.fetch(DSH 0.3): 路由照常服务，不再退化成 503', async () => {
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

test('宿主既无 requestRejection 也无 connection.fetch: 不登记任何路由（fail-closed）', () => {
  const routes = applyDshRoutesOnly({}, { withFetch: false });
  assert.equal(routes.size, 0);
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
  assert.equal(calls[0].self, connection, 'requestRejection 的 this 必须是 connection');
  assert.equal(calls[0].request.method, 'GET');
  // 宿主看到的是完整路径，不是去掉 /api/connector 前缀后的路径。
  assert.equal(calls[0].request.url, '/api/connector/sessions');
  assert.equal(typeof calls[0].request.headers, 'object');
});

test('宿主拒绝(401): 返回 401 UNAUTHORIZED', async () => {
  const routes = applyDshRoutesOnly({ requestRejection: () => 401 });
  const sessions = await callRoute(routes.get('/api/connector/sessions'));
  assert.equal(sessions.status, 401);
  assert.equal(sessions.body.ok, false);
  assert.equal(sessions.body.error.code, 'UNAUTHORIZED');
});

test('宿主拒绝面板请求: 面板路由同样被拦下，不会碰到绑定状态', async () => {
  const calls = [];
  const routes = applyDshRoutesOnly({
    requestRejection(request) {
      calls.push(request);
      return 403;
    },
  });
  const documents = await callRoute(routes.get('/api/connector/pane/documents'), 'POST');
  assert.equal(documents.status, 403);
  assert.equal(documents.body.ok, false);
  assert.equal(documents.body.error.code, 'FORBIDDEN');
  assert.equal(calls.length, 1);
  assert.equal(calls[0].method, 'POST');
  assert.equal(calls[0].url, '/api/connector/pane/documents');
});

test('宿主放行: 请求继续走插件自己的 token 校验', async () => {
  const calls = [];
  const routes = applyDshRoutesOnly({
    requestRejection(request) {
      calls.push(request);
      return undefined;
    },
  });
  const sessions = await callRoute(routes.get('/api/connector/sessions'));
  assert.equal(calls.length, 1);
  assert.equal(sessions.status, 401);
  assert.equal(sessions.body.error.code, 'UNAUTHORIZED');
});

test('现状记录: health / handshake 在插件层准入之前返回，由 DSH 宿主桥负责准入', async () => {
  const routes = applyDshRoutesOnly({ requestRejection: () => 403 });
  const health = await callRoute(routes.get('/api/connector/health'));
  assert.equal(health.status, 200);
  assert.equal(health.body.ok, true);
  const handshake = await callRoute(routes.get('/api/connector/handshake'));
  assert.equal(handshake.status, 200);
  assert.equal(typeof handshake.body.token, 'string');
});
