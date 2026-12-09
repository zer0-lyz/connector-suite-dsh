// 把文档读写工具登记到 DSH 对话里。
//
// 登记后用户在对话里说"读一下 A1 到 B10"，DSH 就会直接调对应的工具。
// 执行时把请求转给原版后台（加载项连的就是它），所以不需要插件自己
// 再维护一套文档连接。
//
// 身份从 exec.agent.session.id 取，不能自己造；工具名里的点号换成下划线，
// 因为 DSH 的工具名不允许点号。这两点和原版薄插件的做法一致。
import { callDocumentTool, bridgeIdForHost } from './legacyBridge.js';

// 对话里暴露的工具：两侧加载项实际声明的全部 182 个能力
// （WPS 116 + Office 66），和各自后台放行的清单一一对应。
//
// 装了原版薄插件时，撞名的工具会被 alreadyRegistered 跳过、由原版提供；没装原版时
// 这一个插件就能读写文档、改格式。所以清单按"全量"写，不按"增量"写。
const ALLOWED = new Set([
  // —— WPS 表格（22 个）——
  'et.add_worksheet', 'et.clear_range', 'et.create_chart', 'et.delete_range', 'et.delete_sheet_overlays', 'et.delete_worksheet', 'et.find_cells', 'et.format_range', 'et.insert_picture', 'et.insert_range', 'et.insert_shape', 'et.inspect_sheet_overlays', 'et.list_worksheets', 'et.read_format_sample', 'et.read_range', 'et.read_selection', 'et.rename_worksheet', 'et.save_workbook', 'et.select_range', 'et.verify_range', 'et.write_blocks', 'et.write_range',
  // —— WPS 文字（94 个）——
  'wpp.accept_all_revisions', 'wpp.accept_revision', 'wpp.add_comment', 'wpp.add_comment_by_text', 'wpp.add_comments_batch', 'wpp.apply_cell_format', 'wpp.apply_merged_cells', 'wpp.apply_paragraph_format_by_indexes', 'wpp.apply_style', 'wpp.apply_table_format', 'wpp.apply_table_format_template', 'wpp.apply_text_format', 'wpp.capture_table_format', 'wpp.compare_paragraph_format', 'wpp.copy_paragraph_format', 'wpp.copy_selected_paragraph_format_to_indexes', 'wpp.copy_table_style', 'wpp.delete_comment', 'wpp.delete_extra_blank_paragraphs', 'wpp.delete_image', 'wpp.delete_table_columns', 'wpp.delete_table_format_template', 'wpp.delete_table_rows', 'wpp.duplicate_table_appearance', 'wpp.ensure_table_sync_anchor', 'wpp.find_block', 'wpp.find_text', 'wpp.format_image', 'wpp.format_selection', 'wpp.format_table', 'wpp.format_table_columns', 'wpp.format_table_range', 'wpp.format_table_rows', 'wpp.get_paragraph_range', 'wpp.get_selection_range', 'wpp.insert_after_paragraph', 'wpp.insert_before_paragraph', 'wpp.insert_image', 'wpp.insert_news_article', 'wpp.insert_page_break', 'wpp.insert_paragraph_break', 'wpp.insert_table', 'wpp.insert_table_after_paragraph', 'wpp.insert_table_before_paragraph', 'wpp.insert_table_columns', 'wpp.insert_table_rows', 'wpp.insert_table_with_layout', 'wpp.insert_text', 'wpp.list_paragraphs', 'wpp.list_styles', 'wpp.list_table_format_templates', 'wpp.list_tables', 'wpp.merge_table_cells', 'wpp.read_cell_format', 'wpp.read_column_widths', 'wpp.read_comments', 'wpp.read_document_identity', 'wpp.read_document_text', 'wpp.read_format', 'wpp.read_images', 'wpp.read_merged_cells', 'wpp.read_paragraph_format', 'wpp.read_revisions', 'wpp.read_row_heights', 'wpp.read_selection', 'wpp.read_table', 'wpp.read_table_cell', 'wpp.read_table_cell_styles', 'wpp.read_table_format', 'wpp.read_table_format_range', 'wpp.read_table_format_sample', 'wpp.read_table_structure', 'wpp.read_text_format', 'wpp.reject_all_revisions', 'wpp.reject_revision', 'wpp.replace_between_anchors', 'wpp.replace_block', 'wpp.replace_current_paragraph', 'wpp.replace_paragraph', 'wpp.replace_table_values', 'wpp.replace_text', 'wpp.reset_table_layout', 'wpp.resolve_table_sync_anchor', 'wpp.save_document', 'wpp.save_table_format_template', 'wpp.select_current_paragraph', 'wpp.select_paragraph', 'wpp.select_range', 'wpp.select_table', 'wpp.set_column_widths', 'wpp.set_paragraph', 'wpp.set_row_heights', 'wpp.set_track_changes', 'wpp.write_table_cell',
  // —— Office 表格（31 个）——
  'excel.add_comment', 'excel.add_image', 'excel.add_table', 'excel.add_worksheet', 'excel.apply_report_table_preset', 'excel.autofit_columns', 'excel.clear_range', 'excel.delete_image', 'excel.delete_range', 'excel.delete_table', 'excel.delete_worksheet', 'excel.ensure_named_range_anchor', 'excel.find_cells', 'excel.format_image', 'excel.format_range', 'excel.format_table', 'excel.get_column_widths', 'excel.get_data_validation', 'excel.insert_range', 'excel.list_comments', 'excel.list_tables', 'excel.list_worksheets', 'excel.read_named_range', 'excel.read_range', 'excel.read_selection', 'excel.read_used_range', 'excel.rename_worksheet', 'excel.select_range', 'excel.set_data_validation', 'excel.write_blocks', 'excel.write_range',
  // —— Office 文字（35 个）——
  'word.add_comment', 'word.add_comment_to_range', 'word.apply_document_preset', 'word.apply_style', 'word.apply_table_format_template', 'word.apply_table_settings', 'word.capture_table_format', 'word.copy_table_style', 'word.delete_image', 'word.delete_table_format_template', 'word.ensure_table_sync_anchor', 'word.find_text', 'word.format_image', 'word.format_news_article', 'word.format_paragraphs', 'word.format_selection', 'word.format_table', 'word.format_tables', 'word.insert_image', 'word.insert_table', 'word.insert_text', 'word.list_table_format_templates', 'word.read_comments', 'word.read_document_identity', 'word.read_document_structure', 'word.read_revisions', 'word.read_selection', 'word.read_table_style', 'word.read_tables', 'word.replace_table_values', 'word.replace_text_tracked', 'word.resolve_table_sync_anchor', 'word.save_table_format_template', 'word.select_table', 'word.set_paragraph',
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

/**
 * 这个工具在当前作用域里是否已经被别人登记了。
 * DSH 的 tools.register 对重名直接抛错（tool "x" is already registered），
 * 而本插件的 26 个文档工具和原版两个薄插件（wps-connector-deepseek /
 * office-connector-deepseek）登记的名字完全一样。装了原版就必然全部撞名，
 * 逐个登记会全部失败。撞名的工具功能上由原版薄插件提供（同一个后台），
 * 所以这里主动跳过，不再报错。
 */
function alreadyRegistered(tools, name) {
  try {
    if (typeof tools.get === 'function') return tools.get(name) !== undefined;
  } catch { /* 查不到就当没登记，继续走 register */ }
  return false;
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
  const skipped = [];

  for (const name of ALLOWED) {
    const schema = byName.get(name);
    if (!schema) continue; // 打包清单里没有就跳过，不影响其它工具

    const publicName = name.replace('.', '_');

    // 名字已被别的插件占用时跳过：这个工具的能力别人已经在提供，注册两份会互相顶掉。
    if (alreadyRegistered(tools, publicName)) {
      skipped.push(publicName);
      continue;
    }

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
  state.documentToolsSkipped = skipped;
  ctx.logger?.info?.(
    `connector-suite: 文档工具登记 ${registered.length} 个` +
    (skipped.length ? `，跳过 ${skipped.length} 个（名字已被其它插件占用）` : ''),
  );
  return () => { for (const off of offs) { try { off(); } catch {} } };
}

export { ALLOWED };
