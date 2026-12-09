// 登记一个状态查询工具，可以直接在 DSH 对话里检查插件是否正常。
// tools 服务用可选方式获取（ctx.get），拿不到就跳过，不影响插件其它部分。
export function registerStatusTool(ctx, state) {
  let tools = null;
  try { tools = typeof ctx.get === 'function' ? ctx.get('tools') : null; } catch { tools = null; }
  if (!tools || typeof tools.register !== 'function') return () => {};

  const off = tools.register({
    name: 'connector_suite_status',
    isConcurrencySafe: () => true,
    description: '查看 Connector Suite 插件的运行状态：DSH 接口地址、固定端口、启动时间。用于确认加载项能否连上 DSH。',
    parameters: { type: 'object', properties: {}, additionalProperties: false },
    output: { schema: { type: 'object' }, render: (_args, result) => [{ type: 'text', text: JSON.stringify(result, null, 2) }] },
    async execute() {
      return {
        plugin: 'connector-suite-dsh',
        version: 1,
        running: true,
        startedAt: state.startedAt,
        dshOrigin: state.dshOrigin ?? '（未取得）',
        fixedPort: state.fixedPort ?? null,
        fixedPortError: state.fixedPortError ?? null,
        note: '加载项应访问 fixedPort 地址；DSH 端口每次启动会变化，不要写死。',
      };
    },
  });
  return off;
}
