// 把文档读写工具登记到 DSH 对话里。
//
// 登记后用户在对话里说"读一下 A1 到 B10"，DSH 就会直接调对应的工具。
// 执行时直接走插件自己的命令通道（routes.js 的 runTool）：命令入队 → 加载项取走 →
// 在文档里执行 → 回传结果。不经过本机另装的原版后台，所以原版后台没开也能用。
//
// 身份从 exec.agent.session.id 取，不能自己造；工具名里的点号换成下划线，
// 因为 DSH 的工具名不允许点号。这两点和原版薄插件的做法一致。
import { compileTablePlan } from './tablePlan.js';
import { runTool } from './routes.js';
import { resolveThreadIdentity, lineageHintOf } from './deepseekCatalog.js';
import { structuredToolFailure, withStructuredFailure } from './toolFailure.js';

// 对话里暴露的工具：两侧加载项实际实现了处理器的全部 194 个能力
// （WPS 124 = ET 32 + WPP 92；Office 70 = Excel 35 + Word 35），和各自后台放行的清单一一对应。
//
// 只登记加载项里真的有 command.toolName 分支的能力。宣告了但没有处理器的工具
// （如表格格式模板的保存/列出/应用/删除）一旦登记，DSH 里能调到、发到加载项必抛
// Unsupported command，所以这里不登记。
//
// 独立命名始终优先登记；原有未加前缀的名称仅在未被占用时作为兼容别名登记。
const ALLOWED = new Set([
  // —— WPS 表格（32 个）——
  'et.add_worksheet', 'et.clear_range', 'et.create_chart', 'et.delete_range', 'et.delete_sheet_overlays', 'et.delete_worksheet', 'et.find_cells', 'et.freeze_panes', 'et.format_range', 'et.format_range_batch', 'et.merge_cells', 'et.unmerge_cells', 'et.read_merged_cells', 'et.group_rows', 'et.insert_picture', 'et.insert_range', 'et.insert_shape', 'et.inspect_sheet_overlays', 'et.list_worksheets', 'et.read_format_sample', 'et.read_range', 'et.read_row_outline', 'et.read_selection', 'et.read_used_range', 'et.rename_worksheet', 'et.save_workbook', 'et.select_range', 'et.set_tab_color', 'et.ungroup_rows', 'et.verify_range', 'et.write_blocks', 'et.write_range',
  // —— WPS 文字（92 个）——
  'wpp.accept_all_revisions', 'wpp.accept_revision', 'wpp.add_comment', 'wpp.add_comment_by_text', 'wpp.add_comments_batch', 'wpp.apply_cell_format', 'wpp.apply_merged_cells', 'wpp.unmerge_table_cells', 'wpp.apply_paragraph_format_by_indexes', 'wpp.apply_style', 'wpp.apply_table_format', 'wpp.apply_text_format', 'wpp.capture_table_format', 'wpp.compare_paragraph_format', 'wpp.copy_paragraph_format', 'wpp.copy_selected_paragraph_format_to_indexes', 'wpp.copy_table_style', 'wpp.delete_comment', 'wpp.delete_extra_blank_paragraphs', 'wpp.delete_image', 'wpp.delete_table_columns', 'wpp.delete_table_rows', 'wpp.duplicate_table_appearance', 'wpp.ensure_table_sync_anchor', 'wpp.find_block', 'wpp.find_text', 'wpp.format_image', 'wpp.format_selection', 'wpp.format_table', 'wpp.format_table_columns', 'wpp.format_table_range', 'wpp.format_table_rows', 'wpp.get_paragraph_range', 'wpp.get_selection_range', 'wpp.insert_after_paragraph', 'wpp.insert_before_paragraph', 'wpp.insert_image', 'wpp.insert_news_article', 'wpp.insert_page_break', 'wpp.insert_paragraph_break', 'wpp.insert_table', 'wpp.insert_table_after_paragraph', 'wpp.insert_table_before_paragraph', 'wpp.insert_table_columns', 'wpp.insert_table_rows', 'wpp.insert_table_with_layout', 'wpp.insert_text', 'wpp.list_paragraphs', 'wpp.list_styles', 'wpp.list_tables', 'wpp.merge_table_cells', 'wpp.read_cell_format', 'wpp.read_column_widths', 'wpp.read_comments', 'wpp.read_document_identity', 'wpp.read_document_text', 'wpp.read_format', 'wpp.read_images', 'wpp.read_merged_cells', 'wpp.read_paragraph_format', 'wpp.read_revisions', 'wpp.read_row_heights', 'wpp.read_selection', 'wpp.read_table', 'wpp.read_table_cell', 'wpp.read_table_cell_styles', 'wpp.read_table_format', 'wpp.read_table_format_range', 'wpp.read_table_format_sample', 'wpp.read_table_structure', 'wpp.read_text_format', 'wpp.reject_all_revisions', 'wpp.reject_revision', 'wpp.replace_between_anchors', 'wpp.replace_block', 'wpp.replace_current_paragraph', 'wpp.replace_paragraph', 'wpp.replace_table_values', 'wpp.replace_text', 'wpp.replace_text_batch', 'wpp.reset_table_layout', 'wpp.resolve_table_sync_anchor', 'wpp.save_document', 'wpp.select_current_paragraph', 'wpp.select_paragraph', 'wpp.select_range', 'wpp.select_table', 'wpp.set_column_widths', 'wpp.set_paragraph', 'wpp.set_row_heights', 'wpp.set_track_changes', 'wpp.write_table_cell',
  // —— Office 表格（35 个）——
  'excel.add_comment', 'excel.add_image', 'excel.add_table', 'excel.add_worksheet', 'excel.apply_report_table_preset', 'excel.autofit_columns', 'excel.clear_range', 'excel.delete_image', 'excel.delete_range', 'excel.delete_table', 'excel.delete_worksheet', 'excel.ensure_named_range_anchor', 'excel.find_cells', 'excel.format_image', 'excel.format_range', 'excel.format_range_batch', 'excel.format_table', 'excel.merge_cells', 'excel.unmerge_cells', 'excel.read_merged_cells', 'excel.get_column_widths', 'excel.get_data_validation', 'excel.insert_range', 'excel.list_comments', 'excel.list_tables', 'excel.list_worksheets', 'excel.read_named_range', 'excel.read_range', 'excel.read_selection', 'excel.read_used_range', 'excel.rename_worksheet', 'excel.select_range', 'excel.set_data_validation', 'excel.write_blocks', 'excel.write_range',
  // —— Office 文字（35 个）——
  'word.add_comment', 'word.add_comment_to_range', 'word.apply_document_preset', 'word.apply_style', 'word.apply_table_settings', 'word.copy_table_style', 'word.delete_image', 'word.ensure_table_sync_anchor', 'word.find_text', 'word.format_image', 'word.format_news_article', 'word.format_paragraphs', 'word.format_selection', 'word.format_table', 'word.format_tables', 'word.merge_table_cells', 'word.unmerge_table_cells', 'word.read_merged_cells', 'word.insert_image', 'word.insert_table', 'word.insert_text', 'word.read_comments', 'word.read_document_identity', 'word.read_document_structure', 'word.read_revisions', 'word.read_selection', 'word.read_table_style', 'word.read_tables', 'word.replace_table_values', 'word.replace_text_batch', 'word.replace_text_tracked', 'word.resolve_table_sync_anchor', 'word.save_document', 'word.select_table', 'word.set_paragraph',
]);

// 工具描述和参数直接用随插件打包的那份清单，装插件后就能用，不依赖本机有没有装原版。
// WPS 和 Office 的清单是两份文件（工具名不同、参数不同），这里按族分开加载。
const SCHEMA_SOURCES = [
  { pattern: /^(et|wpp)\./, url: './assets/shared/toolSchemas.js' },
  { pattern: /^(excel|word)\./, url: './assets/shared/officeToolSchemas.js' },
];

let schemaCache = null;
async function loadSchemas() {
  if (schemaCache) return schemaCache;
  const byName = new Map();
  const loaded = await Promise.all(
    SCHEMA_SOURCES.map(async (source) => {
      try {
        const mod = await import(new URL(source.url, import.meta.url).href);
        return { source, tools: mod.tools || [] };
      } catch (error) {
        // 一份清单坏了不影响另一份，对应的工具只是登记不上。
        console.warn(`connector-suite: 读取工具清单 ${source.url} 失败：${error?.message || error}`);
        return { source, tools: [] };
      }
    }),
  );
  for (const { source, tools } of loaded) {
    for (const tool of tools) {
      if (source.pattern.test(tool.name) && !byName.has(tool.name)) byName.set(tool.name, tool);
    }
  }
  schemaCache = byName;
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
 * DSH 的 tools.register 对重名抛错；先检测并跳过，不能覆盖其他插件。
 */
function alreadyRegistered(tools, name) {
  try {
    if (typeof tools.get === 'function') return tools.get(name) != null;
  } catch { /* 查不到就当没登记，继续走 register */ }
  return false;
}

function threadIdOf(exec) {
  const id = exec?.agent?.session?.id;
  if (!id) throw new Error('无法确认当前 DeepSeek 对话身份');
  return String(id);
}

const ROUTING_FIELDS = [
  'projectId', 'projectName', 'projectPath', 'threadId', 'conversationId',
  'documentRole', 'bindingId', 'documentKey', 'binding',
];

// Some DSH/provider schema transports strip nested array items before the
// registered tool is invoked. A JSON string alternative preserves exact matrices
// without guessing dimensions or weakening the existing document/overwrite guards.
function decodeMatrixFields(input, fields, label) {
  const normalized = { ...input };
  for (const field of fields) {
    const jsonField = field + 'Json';
    if (normalized[jsonField] === undefined) {
      const matrix = normalized[field];
      if (matrix != null && (!Array.isArray(matrix) || !matrix.length || matrix.some(row => !Array.isArray(row) || !row.length))) {
        throw new Error(`${label}.${field} must be a non-empty two-dimensional matrix with non-empty rows; use ${jsonField} if the model drops nested items.`);
      }
      continue;
    }
    if (normalized[field] !== undefined) throw new Error(`${label} requires either ${field} or ${jsonField}, not both.`);
    const raw = normalized[jsonField];
    if (typeof raw !== 'string' || raw.length > 4000000) throw new Error(`${label}.${jsonField} must be a JSON string of at most 4000000 characters.`);
    let matrix;
    try { matrix = JSON.parse(raw); } catch { throw new Error(`${label}.${jsonField} is invalid JSON.`); }
    const columns = Array.isArray(matrix?.[0]) ? matrix[0].length : 0;
    const scalar = value => value === null || typeof value === 'string' || typeof value === 'boolean' || (typeof value === 'number' && Number.isFinite(value));
    if (!Array.isArray(matrix) || !matrix.length || !columns || !matrix.every(row => Array.isArray(row) && row.length === columns && row.every(scalar))) {
      throw new Error(`${label}.${jsonField} must encode a rectangular two-dimensional scalar matrix; for A1 use [["value"]].`);
    }
    normalized[field] = matrix;
    delete normalized[jsonField];
  }
  if (Array.isArray(normalized.formulaRanges)) normalized.formulaRanges = normalized.formulaRanges.map((range, i) => decodeMatrixFields(range, ['formulas'], `${label}.formulaRanges[${i}]`));
  return normalized;
}
function normalizeDocumentMatrixInput(toolName, input) {
  if (toolName === 'excel.write_range' || toolName === 'et.write_range') return decodeMatrixFields(input, ['values','formulas','numberFormats'], toolName);
  if ((toolName === 'excel.write_blocks' || toolName === 'et.write_blocks') && input.tablePlanJson !== undefined) {
    if((input.executionMode!==undefined&&input.executionMode!=='incremental')||input.blocks!==undefined)throw new Error('Use tablePlanJson only in incremental mode, mutually exclusive with blocks.');
    const {tablePlanJson,...rest}=input;
    const blocks=compileTablePlan(tablePlanJson);
    if(input.executionMode===undefined&&(input.overwriteConfirmed===true||input.continueOnError===true||input.verifyAfterBatch===false||input.treatLeadingEqualsAsFormula===true||input.forceText===false||blocks.some(b=>b.overwriteConfirmed===true||b.forceText===false||b.treatLeadingEqualsAsFormula===true)))throw new Error('Implicit incremental tablePlanJson requires strict verified, no-overwrite input; explicit reviewed incremental mode is required for advanced options.');
    input={...rest,executionMode:'incremental',blocks};
  }
  if ((toolName === 'excel.write_blocks' || toolName === 'et.write_blocks') && Array.isArray(input.blocks)) {
    return { ...input, blocks: input.blocks.map((block, i) => decodeMatrixFields(block, ['values','formulas','numberFormats'], `blocks[${i}]`)) };
  }
  if (toolName === 'et.verify_range') return decodeMatrixFields(input, ['expectedValues','expectedFormulas'], toolName);
  return input;
}

async function callTool(toolName, input, exec, runner, ctx, call = {}) {
  // 模型输入不能决定身份或绑定范围；sessionId 是明确选择文档的业务参数。
  const safeInput = { ...(input || {}) };
  for (const field of ROUTING_FIELDS) delete safeInput[field];
  const identity = call.identity = await resolveThreadIdentity(ctx, threadIdOf(exec), undefined, lineageHintOf(exec));
  const result = await runner(toolName, normalizeDocumentMatrixInput(toolName, safeInput), { identity });
  // verify_range uses ok for the verification verdict, not execution status.
  const verificationVerdict = toolName === 'et.verify_range'
    && !result?.error && result?.checks && typeof result.formulaErrorCount === 'number';
  if (result?.ok === false && !verificationVerdict) {
    // 回执形态的错误走同一份结构化判定（toolFailure.js）：命中四个码返回对象，其余照旧抛 Error。
    const structured = structuredToolFailure(result.error || {}, identity);
    if (structured) return structured;
    throw new Error(result.error?.message || `${toolName} 执行失败`);
  }
  return result;
}

/**
 * 登记文档读写工具。
 * @param ctx   DSH 上下文
 * @param state 插件运行状态
 */
// 兼容别名的默认策略：不再登记。
//
// 三份同能力工具（mcp__connectors__* + connector_suite_* + 无前缀别名）同时注入时，
// 单次请求的工具数会突破上游模型的 1000 上限（zai 返回 400 code 1214），整轮请求失败。
// 无前缀别名是纯冗余——同名能力在另外两份里都有——所以默认不登记，
// 需要旧名字时用 config.registerLegacyAliases 打开。
const DEFAULT_REGISTER_LEGACY_ALIASES = false;

export async function registerDocumentTools(ctx, state = {}, { runner = runTool, registerLegacyAliases = DEFAULT_REGISTER_LEGACY_ALIASES } = {}) {
  const tools = getTools(ctx);
  if (!tools || typeof tools.register !== 'function') return () => {};

  const byName = await loadSchemas();
  const offs = [];
  const registered = [];
  const skipped = [];
  const independent = [];
  const aliases = [];
  const failed = [];
  const missingSchemas = [];

  for (const name of ALLOWED) {
    const schema = byName.get(name);
    if (!schema) { missingSchemas.push(name); continue; }

    const alias = name.replace('.', '_');
    const names = [[`connector_suite_${alias}`, independent]];
    if (registerLegacyAliases) names.push([alias, aliases]);
    for (const [publicName, group] of names) {
      // 不覆盖任何已有工具，注册时仍须处理并发撞名。
      if (alreadyRegistered(tools, publicName)) {
        skipped.push(publicName);
        continue;
      }
      try {
        offs.push(tools.register({
          name: publicName,
          isConcurrencySafe: () => false,
          description: toolLabel(name) + (schema.description || ''),
          parameters: {
            ...(schema.inputSchema || { type: 'object', additionalProperties: true }),
            properties: {
              ...(schema.inputSchema?.properties || {}),
              requestId: { type: 'string', description: '可选幂等请求号。仅对同一文档、同一操作及完全相同参数的重试复用；不同操作必须使用不同请求号。去重仅在服务运行及保留期内有效。' },
            },
          },
          output: {
            schema: { type: 'object', additionalProperties: true },
            render: (_args, result) => [{ type: 'text', text: JSON.stringify(result) }],
          },
          // 子智能体被拒绝时错误要结构化回传（见 toolFailure.js）：call.identity 暂存
          // resolveThreadIdentity 的结果，包装器用它补齐 details 里缺失的身份字段。
          execute: withStructuredFailure(async (input, exec, call = {}) => callTool(name, input, exec, runner, ctx, call)),
        }));
        registered.push(publicName);
        group.push(publicName);
      } catch (error) {
        failed.push(publicName);
        ctx.logger?.warn?.(`connector-suite: 登记工具 ${publicName} 失败：${error?.message || error}`);
      }
    }
  }

  state.documentTools = registered;
  state.documentToolCount = registered.length;
  state.documentToolsSkipped = skipped;
  state.documentToolsIndependent = independent;
  state.documentToolsAliases = aliases;
  state.documentToolsFailed = failed;
  state.documentToolsMissingSchemas = missingSchemas;
  ctx.logger?.info?.(
    `connector-suite: 文档工具登记 ${registered.length} 个` +
    (skipped.length ? `，跳过 ${skipped.length} 个（名字已被其它插件占用）` : ''),
  );
  return () => { for (const off of offs) { try { off(); } catch {} } };
}

export { ALLOWED };
