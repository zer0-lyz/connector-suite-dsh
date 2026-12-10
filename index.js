import { join } from 'node:path';
import { homedir } from 'node:os';
import {
  handleConnectorFetch, ROUTE_PREFIX, listenFixedPort, listenFixedPortHttps, ensureLoaded, loadTools,
} from './routes.js';
import { registerStatusTool } from './statusTool.js';
import { registerSetupTools } from './setupTool.js';
import { registerBindTools } from './bindTools.js';
import { registerDocumentTools } from './documentTools.js';
import { handlePaneFetch, PANE_ROUTES } from './paneRoutes.js';

export const name = 'connector-suite-dsh';
// Declare every Host service accessed by this plugin; Cordis rejects undeclared access.
// All three services must be mounted before the plugin can activate.
export const inject = ['connection', 'workspaceRegistry', 'sessionController'];

// 不要导出 Config。cordis 的 resolveConfig 写的是 `if (!runtime.Config) return config;
// const result = runtime.Config["~standard"].validate(config)`，导出空对象会被当成有 schema，
// 然后在取 ["~standard"] 时得到 undefined，抛 "Cannot read properties of undefined (reading 'validate')"。
// 配置项直接从 apply(ctx, config) 的第二个参数读取。

const state = {
  startedAt: new Date().toISOString(),
  dshOrigin: null,
  fixedPort: null,
  fixedPortError: null,
  // Office 加载项只认 https，证书缺失时这里记原因。http 端口照常工作，只影响 Office 侧。
  httpsPort: null,
  httpsPortError: null,
  lastSetupAt: null,
  lastSetupOk: null,
};

// 一键配置把证书生成在这个目录，和原版 bridge 用同一对，Office 侧已经信任过它。
const CERT_DIR = process.env.OFFICE_CONNECTOR_CERT_DIR || join(homedir(), '.local/share/office-connector/certs');
const HTTPS_PORT = 40261;

// DSH 端口上只登记静态路径。带会话号或命令号的接口（如 /api/sessions/{id}/heartbeat）
// 在 DSH 的 connection.fetch 里没法用占位符登记，这些走固定端口，加载项本来就走那边。
// 需要从 DSH 端口访问任意接口时，用 /api/connector/call 转发。
const DSH_ROUTES = [
  ['health', ['GET']],
  ['handshake', ['GET']],
  ['ping', ['GET']],
  ['echo', ['POST']],
  ['tools/schema', ['GET']],
  ['debug/commands', ['GET']],
  ['clipboard', ['GET', 'POST']],
  ['sessions', ['GET']],
  ['sessions/register', ['POST']],
  ['deepseek/sessions', ['POST']],
  ['deepseek/tool', ['POST']],
  ['call', ['POST']],
  // Office 加载项的"检查更新"面板。走 DSH 端口时也要有，否则面板会 404。
  ['update/check', ['GET']],
  ['update/apply', ['POST']],
  // 侧边栏面板用的接口：面板和接口同源，不需要加载项那套握手标识。
  ...PANE_ROUTES,
];

export function apply(ctx, config = {}) {
  const fixedPort = Number(config.fixedPort ?? 40260);

  // 固定端口上的面板接口处理函数。
  // 面板跑在 DSH 页面里，DSH 的网页端口每次启动都变，所以面板请求固定端口时是跨源调用：
  // 要放行预检、允许来源，否则浏览器连响应都不给。
  // 安全上只收本机来源：带 origin 的请求必须是 127.0.0.1 / localhost，
  // 不带 origin 的（面板被浏览器策略剥掉 origin 时）放行——监听本来也只绑本机。
  const paneConfig = { officeBaseUrl: config.officeBaseUrl, wpsAddinUrl: config.wpsAddinUrl };
  const PANE_CORS = {
    'access-control-allow-origin': '*',
    'access-control-allow-methods': 'GET,POST,OPTIONS',
    'access-control-allow-headers': 'content-type',
    'access-control-max-age': '600',
  };
  const paneHandler = async (request) => {
    const method = (request.method || 'GET').toUpperCase();
    if (method === 'OPTIONS') return new Response(null, { status: 204, headers: PANE_CORS });
    const origin = String(request.headers.get('origin') || '');
    if (origin) {
      let host = '';
      try { host = new URL(origin).hostname; } catch { host = ''; }
      if (host !== '127.0.0.1' && host !== 'localhost' && host !== '[::1]') {
        return new Response(JSON.stringify({ ok: false, error: { code: 'FORBIDDEN', message: '面板接口只接受本机页面发来的请求' } }), {
          status: 403, headers: { 'content-type': 'application/json; charset=utf-8', ...PANE_CORS },
        });
      }
    }
    try {
      const response = await handlePaneFetch(request, { admit: null, state, config: paneConfig });
      const headers = new Headers(response.headers);
      for (const [key, value] of Object.entries(PANE_CORS)) headers.set(key, value);
      return new Response(response.body, { status: response.status, headers });
    } catch (error) {
      ctx.logger?.error?.(`connector-suite: 面板接口出错 ${error?.message || error}`);
      return new Response(JSON.stringify({ ok: false, error: { code: 'INTERNAL', message: String(error?.message || error) } }), {
        status: 500, headers: { 'content-type': 'application/json; charset=utf-8', ...PANE_CORS },
      });
    }
  };

  // 1. 在 DSH 自己的端口上登记接口
  ctx.effect(() => {
    const reg = ctx.connection && ctx.connection.fetch;
    if (!reg || typeof reg.register !== 'function') {
      ctx.logger?.warn?.('connector-suite: connection.fetch 不可用，DSH 路由未注册');
      return () => {};
    }
    const disposers = [];
    for (const [name, methods] of DSH_ROUTES) {
      const path = `${ROUTE_PREFIX}/${name}`;
      const isPane = name.startsWith('pane/');
      // GET/HEAD 必须用 buffered，不能用 streaming。
      // DSH 的 http-bridge 在 streaming 模式下会给每个请求都挂上 body 流
      // （Readable.toWeb(req)），而 WHATWG Request 禁止 GET/HEAD 带 body，
      // 构造时直接抛 "Request with GET/HEAD method cannot have body"。
      // 这个抛出发生在 DSH 的 bridge 里，被 webserver 的兜底接住 → 返回空的 400。
      // buffered 模式下 bridge 先把 body 读完再构造 Request，GET 无 body 就不挂 body。
      const needsStream = methods.some((method) => method !== 'GET' && method !== 'HEAD');
      try {
        const off = reg.register({
          path,
          methods,
          requestBody: needsStream ? 'streaming' : 'buffered',
          fetch: async (request) => {
            const origin = typeof request.url === 'string' ? new URL(request.url).origin : null;
            state.dshOrigin = origin;
            const admit = (r) => ctx.connection.requestRejection?.(r);
            try {
              // 面板接口自己处理，不走加载项那套标识检查。
              return isPane
                ? await handlePaneFetch(request, {
                  admit,
                  state,
                  config: { officeBaseUrl: config.officeBaseUrl, wpsAddinUrl: config.wpsAddinUrl },
                })
                : await handleConnectorFetch(request, { admit, origin, dshContext: ctx });
            } catch (error) {
              ctx.logger?.error?.(`connector-suite: ${error?.message || error}`);
              return new Response(JSON.stringify({ ok: false, error: { code: 'INTERNAL', message: String(error?.message || error) } }), {
                status: 500, headers: { 'content-type': 'application/json; charset=utf-8' },
              });
            }
          },
        });
        disposers.push(off);
      } catch (error) {
        ctx.logger?.warn?.(`connector-suite: 路由登记失败 ${path}：${error?.message || error}`);
      }
    }
    return async () => { for (const off of disposers) { try { await off(); } catch {} } };
  }, 'connector-suite: dsh routes');

  // 2. 占用固定端口，给加载项一个稳定地址
  ctx.effect(() => {
    let close;
    let disposed = false;
    listenFixedPort(fixedPort, '127.0.0.1', paneHandler, ctx).then((fn) => {
      if (disposed) return fn();
      close = fn;
      state.fixedPort = fixedPort;
      ctx.logger?.info?.(`connector-suite: 固定端口 ${fixedPort} 已就绪`);
    }).catch((error) => {
      state.fixedPortError = String(error?.message || error);
      ctx.logger?.warn?.(`connector-suite: 固定端口 ${fixedPort} 无法使用（${state.fixedPortError}），加载项将只能通过 DSH 端口访问`);
    });
    return () => { disposed = true; return close?.(); };
  }, 'connector-suite: fixed port');

  // 3. 再开一条 https：Office 的 manifest 里写死了 https://localhost:40261，不给 tls 就加载不出任务窗格。
  //    证书读不到不崩——WPS 侧走 http 仍然可用，只把原因记进 state.httpsPortError 让人能查。
  ctx.effect(() => {
    let close;
    let disposed = false;
    listenFixedPortHttps(HTTPS_PORT, {
      certPath: join(CERT_DIR, 'localhost.pem'),
      keyPath: join(CERT_DIR, 'localhost-key.pem'),
      paneHandler,
      dshContext: ctx,
    }).then((fn) => {
      if (disposed) return fn();
      close = fn;
      state.httpsPort = HTTPS_PORT;
      state.httpsPortError = null;
      ctx.logger?.info?.(`connector-suite: https 端口 ${HTTPS_PORT} 已就绪`);
    }).catch((error) => {
      state.httpsPortError = String(error?.message || error);
      ctx.logger?.warn?.(`connector-suite: https 端口 ${HTTPS_PORT} 未启用（${state.httpsPortError}），Office 加载项无法加载，WPS 侧不受影响`);
    });
    return () => { disposed = true; return close?.(); };
  }, 'connector-suite: https port');

  // 4. 状态查询工具
  ctx.effect(() => registerStatusTool(ctx, state), 'connector-suite: status tool');

  // 5. 配置工具：检查配置状态、执行一键配置
  ctx.effect(() => registerSetupTools(ctx, state, {
    officeBaseUrl: config.officeBaseUrl,
    wpsAddinUrl: config.wpsAddinUrl,
  }), 'connector-suite: setup tools');

  // 6. 对话侧绑定：列出打开的文档、绑定到当前对话、解除绑定。
  //    用户不用再回 WPS/Office 面板点"保存项目绑定"。
  ctx.effect(() => registerBindTools(ctx, state), 'connector-suite: bind tools');

  // 7. 文档读写工具：绑定后直接读写 WPS 表格/文字。
  //    登记要读工具清单，所以是异步的；失败只记日志，不影响其它部分。
  ctx.effect(() => {
    let dispose = () => {};
    let disposed = false;
    registerDocumentTools(ctx, state).then((off) => {
      if (disposed) return off();
      dispose = off;
    }).catch((error) => {
      ctx.logger?.warn?.(`connector-suite: 文档工具登记失败：${error?.message || error}`);
    });
    return () => { disposed = true; return dispose(); };
  }, 'connector-suite: document tools');

  // 8. 启动时读磁盘上的绑定和对话状态，并预热工具清单
  ctx.effect(() => {
    ensureLoaded().then(
      () => ctx.logger?.info?.('connector-suite: 绑定数据已载入'),
      (error) => ctx.logger?.warn?.(`connector-suite: 绑定数据载入失败：${error?.message || error}`),
    );
    loadTools().then(
      (tools) => ctx.logger?.info?.(`connector-suite: 工具清单 ${tools.length} 条`),
      () => {},
    );
    return () => {};
  }, 'connector-suite: preload');
}
