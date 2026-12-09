import {
  handleConnectorFetch, ROUTE_PREFIX, listenFixedPort, ensureLoaded, loadTools,
} from './routes.js';
import { registerStatusTool } from './statusTool.js';
import { registerSetupTools } from './setupTool.js';

export const name = 'connector-suite-dsh';
// connection：路由登记（connection.fetch）和安全检查（requestRejection）都从这里拿。
// 注意：inject 里不要写不存在的服务名，否则整条插件会一直等待、加载不了。
export const inject = ['connection'];

// 不要导出 Config。cordis 的 resolveConfig 写的是 `if (!runtime.Config) return config;
// const result = runtime.Config["~standard"].validate(config)`，导出空对象会被当成有 schema，
// 然后在取 ["~standard"] 时得到 undefined，抛 "Cannot read properties of undefined (reading 'validate')"。
// 配置项直接从 apply(ctx, config) 的第二个参数读取。

const state = {
  startedAt: new Date().toISOString(),
  dshOrigin: null,
  fixedPort: null,
  fixedPortError: null,
  lastSetupAt: null,
  lastSetupOk: null,
};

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
];

export function apply(ctx, config = {}) {
  const fixedPort = Number(config.fixedPort ?? 40260);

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
      try {
        const off = reg.register({
          path,
          methods,
          requestBody: 'streaming',
          fetch: async (request) => {
            const origin = typeof request.url === 'string' ? new URL(request.url).origin : null;
            state.dshOrigin = origin;
            try {
              return await handleConnectorFetch(request, { admit: (r) => ctx.connection.requestRejection?.(r), origin });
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
    listenFixedPort(fixedPort).then((fn) => {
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

  // 3. 状态查询工具
  ctx.effect(() => registerStatusTool(ctx, state), 'connector-suite: status tool');

  // 4. 配置工具：检查配置状态、执行一键配置
  ctx.effect(() => registerSetupTools(ctx, state, {
    officeBaseUrl: config.officeBaseUrl,
    wpsAddinUrl: config.wpsAddinUrl,
  }), 'connector-suite: setup tools');

  // 5. 启动时读磁盘上的绑定和对话状态，并预热工具清单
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
