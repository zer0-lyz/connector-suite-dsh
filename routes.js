// 接口处理逻辑。
// 写成不依赖 DSH 的普通函数，这样可以离线测试，也方便以后搬到别的宿主。
// 两种宿主：
//   - DSH 的 connection.fetch：传入一个 Request，返回一个 Response
//   - 固定端口的 node:http：传入 req/res，内部也转成 Request
import { createServer } from 'node:http';
import { timingSafeEqual, randomBytes } from 'node:crypto';

// connection.fetch 只接受 /api 下的精确路径，所以接口统一挂在 /api/connector 下
export const ROUTE_PREFIX = '/api/connector';

// 每次启动生成一个随机标识。加载项先从固定端口取到它，再带着它访问，
// 这样其他本机程序无法直接冒充加载项。只做基本防护，不替代系统权限。
let processToken = randomBytes(24).toString('hex');
export function resetToken() { processToken = randomBytes(24).toString('hex'); }

const json = (status, body) => new Response(JSON.stringify(body), {
  status,
  headers: { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' },
});

function tokenMatches(sent) {
  const a = Buffer.from(String(sent || ''));
  const b = Buffer.from(processToken);
  return a.length === b.length && timingSafeEqual(a, b);
}

const unauthorized = () => json(401, { ok: false, error: { code: 'UNAUTHORIZED', message: '访问标识缺失或不正确，请先调用 handshake' } });

/**
 * 处理一个加载项请求（Request → Response）。
 * @param opts.admit  可选。DSH 环境下传入 ctx.connection.requestRejection，沿用 DSH 自己的安全检查。
 * @param opts.origin 可选。当前 DSH 的访问地址，用于告诉加载项。
 */
export async function handleConnectorFetch(request, { admit, origin } = {}) {
  const url = new URL(request.url || '/', 'http://127.0.0.1');
  const path = url.pathname;
  const method = (request.method || 'GET').toUpperCase();

  // 1. 先走宿主自己的安全检查（DSH 环境下会拒绝跨站请求和非本机访问）
  if (admit) {
    const rejection = admit({ method, url: path + url.search, headers: Object.fromEntries(request.headers) });
    if (rejection !== undefined && rejection !== null) {
      return json(rejection, { ok: false, error: { code: rejection === 401 ? 'UNAUTHORIZED' : 'FORBIDDEN', message: 'rejected by host' } });
    }
  }
  // 2. 浏览器发出的跨站请求直接拒绝
  if (request.headers.get('sec-fetch-site') === 'cross-site') {
    return json(403, { ok: false, error: { code: 'FORBIDDEN', message: '不接受跨站请求' } });
  }
  // 说明：这里不再检查 Host 头。标准 Request 对象读不到 Host（Node 会丢弃手动设置的 Host，
  // DSH 转发时同样拿不到），而 DSH 自己的安全检查（requestRejection）已经严格校验过 Host 和来源；
  // 固定端口那条路只绑定 127.0.0.1，外部网络访问不到。

  // 健康检查：不需要标识，任何本机程序都能用来确认插件在线
  if (path === `${ROUTE_PREFIX}/health` && method === 'GET') {
    return json(200, { ok: true, plugin: 'connector-suite-dsh', version: 1, origin: origin ?? null, time: new Date().toISOString() });
  }
  // 取访问标识：加载项启动时调用一次
  if (path === `${ROUTE_PREFIX}/handshake` && method === 'GET') {
    return json(200, { token: processToken, origin: origin ?? null });
  }
  // 以下接口必须带正确的标识
  const known = (path === `${ROUTE_PREFIX}/ping` && method === 'GET') || (path === `${ROUTE_PREFIX}/echo` && method === 'POST');
  if (!known) {
    return json(404, { ok: false, error: { code: 'NOT_FOUND', message: `没有这个接口：${method} ${path}` } });
  }
  if (!tokenMatches(request.headers.get('x-connector-token'))) return unauthorized();

  if (path === `${ROUTE_PREFIX}/ping`) {
    return json(200, { ok: true, pong: true, via: origin ? 'dsh' : 'fixed-port' });
  }
  let body;
  try { body = await request.json(); } catch { return json(400, { ok: false, error: { code: 'BAD_JSON', message: '请求内容不是合法的 JSON' } }); }
  return json(200, { ok: true, echo: body });
}

/**
 * 在固定端口上开一个监听，把请求交给同一套处理逻辑。
 * 加载项永远访问这个固定端口，不需要知道 DSH 这次启动用的是哪个端口。
 * @returns 关闭函数
 */
export async function listenFixedPort(port, host = '127.0.0.1') {
  const server = createServer(async (req, res) => {
    try {
      const url = new URL(req.url || '/', `http://${host}:${port}`);
      // 把 node 的请求转成标准 Request 对象，和 DSH 那条路走同一个处理函数
      const headers = new Headers();
      for (const [key, value] of Object.entries(req.headers)) {
        if (value === undefined) continue;
        if (Array.isArray(value)) for (const v of value) headers.append(key, v);
        else headers.set(key, value);
      }
      const hasBody = req.method !== 'GET' && req.method !== 'HEAD';
      const request = new Request(url, { method: req.method, headers, body: hasBody ? req : undefined, duplex: 'half' });
      const response = await handleConnectorFetch(request, { origin: null });
      res.writeHead(response.status, Object.fromEntries(response.headers));
      res.end(Buffer.from(await response.arrayBuffer()));
    } catch (error) {
      if (!res.headersSent) res.writeHead(500, { 'content-type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: false, error: { code: 'INTERNAL', message: String(error?.message || error) } }));
    }
  });
  await new Promise((resolve, reject) => { server.once('error', reject); server.listen(port, host, resolve); });
  return () => new Promise((resolve) => { server.close(() => resolve()); server.closeAllConnections?.(); });
}
