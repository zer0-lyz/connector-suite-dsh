// 把文档读写工具登记到 DSH 对话里。
//
// 登记后用户在对话里说"读一下 A1 到 B10"，DSH 就会直接调对应的工具。
// 执行时把请求转给原版后台（加载项连的就是它），所以不需要插件自己
// 再维护一套文档连接。
//
// 身份从 exec.agent.session.id 取，不能自己造；工具名里的点号换成下划线，
// 因为 DSH 的工具名不允许点号。这两点和原版薄插件的做法一致。
import { callDocumentTool, bridgeIdForHost } from './legacyBridge.js';

// 对话里暴露的工具：只放读写和格式化这类高频操作，不放面板管理类。
// 清单和原版薄插件保持一致，多的会让人困惑，少的会没法用。
const ALLOWED = new Set([
  // WPS 表格
  'et.read_selection', 'et.list_worksheets', 'et.read_range', 'et.write_range',
  'et.write_blocks', 'et.format_range', 'et.verify_range', 'et.save_workbook',
  // WPS 文字
  'wpp.read_selection', 'wpp.read_document_text', 'wpp.find_text', 'wpp.replace_text',
  'wpp.read_table', 'wpp.write_table_cell', 'wpp.save_document',
  // Office 表格
  'excel.read_selection', 'excel.list_worksheets', 'excel.read_range', 'excel.write_range',
  'excel.write_blocks', 'excel.format_range',
  // Office 文字
  'word.read_selection', 'word.find_text', 'word.read_tables', 'word.insert_text', 'word.add_comment',
]);

// 工具描述和参数直接用随插件打包的那份清单，装插件后就能用，不依赖本机有没有装原版。
// WPS 和 Office 的清单是两份文件（工具名不同、参数不同），这里按族分开加载。
const SCHEMA_SOURCES = [
  { pattern: /^(et|wpp)\./, url: './assets/shared/toolSchemas.js' },
  { pattern: /^(excel|word)\./, url: './assets/shared/officeToolSchemas.js' },
];

async function loadSchemas() {
  const byName = new Map();
  for (const source of SCHEMA_SOURCES) {
    try {
      const mod = await import(new URL(source.url, import.meta.url).href);
      for (const tool of mod.tools || []) {
        if (source.pattern.test(tool.name) && !byName.has(tool.name)) byName.set(tool.name, tool);
      }
    } catch (error) {
      // 一份清单坏了不影响另一份，对应的工具只是登记不上。
      console.warn(`connector-suite: 读取工具清单 ${source.url} 失败：${error?.message || error}`);
    }
  }
  return byName;
}

const DESCRIPTION_PREFIX = {
  et: 'WPS 表格',
  wpp: 'WPS 文字',
  excel: 'Excel',
  word: 'Word',
};

function toolLabel(name) {
  const family = name.split('.')[0];
  return `${DESCRIPTION_PREFIX[family] || family}：`;
}

function getTools(ctx) {
  try { return typeof ctx.get === 'function' ? ctx.get('tools') : null; } catch { return null; }
}

function threadIdOf(exec) {
  const id = exec?.agent?.session?.id;
  if (!id) throw new Error('无法确认当前 DeepSeek 对话身份');
  return String(id);
}

async function callTool(toolName, input, exec) {
  // 工具族决定走哪个后台：et/wpp 归 WPS，excel/word 归 Office。
  const bridgeId = bridgeIdForHost(toolName.split('.')[0]);
  const result = await callDocumentTool(bridgeId, toolName, input || {}, threadIdOf(exec));
  if (result?.ok === false) {
    throw new Error(result.error?.message || `${toolName} 执行失败`);
  }
  return result;
}

/**
 * 登记文档读写工具。
 * @param ctx   DSH 上下文
 * @param state 插件运行状态
 */
export async function registerDocumentTools(ctx, state = {}) {
  const tools = getTools(ctx);
  if (!tools || typeof tools.register !== 'function') return () => {};

  const byName = await loadSchemas();
  const offs = [];
  const registered = [];

  for (const name of ALLOWED) {
    const schema = byName.get(name);
    if (!schema) continue; // 打包清单里没有就跳过，不影响其它工具

    const publicName = name.replace('.', '_');
    try {
      offs.push(tools.register({
        name: publicName,
        isConcurrencySafe: () => false,
        description: toolLabel(name) + (schema.description || ''),
        parameters: schema.inputSchema || { type: 'object', properties: {}, additionalProperties: true },
        output: {
          schema: { type: 'object', additionalProperties: true },
          render: (_args, result) => [{ type: 'text', text: JSON.stringify(result, null, 2) }],
        },
        async execute(input, exec) {
          return callTool(name, input, exec);
        },
      }));
      registered.push(publicName);
    } catch (error) {
      ctx.logger?.warn?.(`connector-suite: 登记工具 ${publicName} 失败：${error?.message || error}`);
    }
  }

  state.documentTools = registered;
  state.documentToolCount = registered.length;
  ctx.logger?.info?.(`connector-suite: 已登记 ${registered.length} 个文档工具`);
  return () => { for (const off of offs) { try { off(); } catch {} } };
}

export { ALLOWED };
