// 登记一个状态查询工具，可以直接在 DSH 对话里检查插件是否正常。
// tools 服务用可选方式获取（ctx.get），拿不到就跳过，不影响插件其它部分。
import { BRIDGES, probeBridge } from './legacyBridge.js';

export function registerStatusTool(ctx, state) {
  let tools = null;
  try { tools = typeof ctx.get === 'function' ? ctx.get('tools') : null; } catch { tools = null; }
  if (!tools || typeof tools.register !== 'function') return () => {};

  const off = tools.register({
    name: 'connector_suite_status',
    isConcurrencySafe: () => true,
    description: '查看 Connector Suite 插件的运行状态：DSH 接口地址、固定端口、WPS / Office 后台是否连得上、已登记的工具数。文档读写失败时先用它排查。',
    parameters: { type: 'object', properties: {}, additionalProperties: false },
    output: { schema: { type: 'object' }, render: (_args, result) => [{ type: 'text', text: JSON.stringify(result, null, 2) }] },
    async execute() {
      const bridges = await Promise.all(BRIDGES.map(async (bridge) => ({
        id: bridge.id,
        label: bridge.label,
        url: bridge.base,
        reachable: await probeBridge(bridge.id),
      })));
      return {
        plugin: 'connector-suite-dsh',
        version: 1,
        running: true,
        startedAt: state.startedAt,
        dshOrigin: state.dshOrigin ?? '（未取得）',
        fixedPort: state.fixedPort ?? null,
        fixedPortError: state.fixedPortError ?? null,
        bridges,
        documentToolCount: state.documentToolCount ?? 0,
        documentTools: state.documentTools ?? [],
        // 名字已被别的插件（通常是原版薄插件）占用、所以本插件没重复登记的工具。
        // 这些工具照样能用，只是提供者是另一个插件。
        documentToolsSkipped: state.documentToolsSkipped ?? [],
        lastBindAt: state.lastBindAt ?? null,
        lastBindDocument: state.lastBindDocument ?? null,
        note: '文档读写走 WPS / Office 后台（bridges）。某个后台 reachable 为 false 时，对应的文档工具会失败。',
      };
    },
  });
  return off;
}
