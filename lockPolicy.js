// 纯策略层：把一次文档写请求分类成「整文档锁」还是「区域锁」。
// 无任何依赖、无 IO，只做判定；锁的存取由 lock store 另行实现。
// 规则：
//   - structure 类表格操作（建删表/合并/插删行列等）→ 整文档锁；
//   - 带明确 address + sheetName 的表格写 → 区域锁（同表才可能冲突）；
//   - 其余（未带地址、地址不可解析、非表格宿主）→ 保守整文档锁。

const DEFAULT_LOCK_WAIT_MS = 20000;
const MAX_LOCK_WAIT_MS = 120000;

/** 结构类表格写工具（点分名与下划线别名经 normalizeToolName 归一后共用同一集合）。 */
const STRUCTURE_TOOLS = new Set([
  'add_worksheet',
  'delete_worksheet',
  'rename_worksheet',
  'rename_worksheet_verified',
  'set_worksheet_visibility',
  'insert_range',
  'insert_columns_verified',
  'delete_range',
  'merge_cells',
  'merge_cells_verified',
  'unmerge_cells_verified',
  'unmerge_cells',
  'group_rows',
  'ungroup_rows',
  'insert_picture',
  'insert_shape',
  'create_chart',
  'create_chart_verified',
]);

/** 表格最大列/行（XFD1048576 整表形式也应能经普通路径解析）。 */
const MAX_COLUMN = 16384; // XFD
const MAX_ROW = 1048576;

const A1_RANGE_RE = /^\$?([A-Za-z]{1,3})\$?([0-9]{1,7})(?::\$?([A-Za-z]{1,3})\$?([0-9]{1,7}))?$/;

/**
 * documentLockWaitMs(): number
 * 读 WPS_CONNECTOR_DOCUMENT_LOCK_WAIT_MS；缺省 20000；0 表示不等待；
 * 非法值（非纯数字、负数、小数、空串）回退缺省；合法值夹取到 0..120000。
 */
export function documentLockWaitMs() {
  const raw = process.env.WPS_CONNECTOR_DOCUMENT_LOCK_WAIT_MS;
  if (typeof raw === 'string') {
    const trimmed = raw.trim();
    if (/^[0-9]+$/.test(trimmed)) {
      return Math.min(MAX_LOCK_WAIT_MS, parseInt(trimmed, 10));
    }
  }
  return DEFAULT_LOCK_WAIT_MS;
}

/**
 * normalizeToolName(toolName): string
 * 小写并把第一个 '.' 换成 '_'：'et.format_range' → 'et_format_range'；
 * 无点的 'et_format_range' 原样小写返回。保留宿主前缀，使点分名与
 * 旧别名归一到同一键，且 classifyWriteDemand 能用 startsWith('et') 判宿主。
 * 非字符串返回 ''。
 */
export function normalizeToolName(toolName) {
  if (typeof toolName !== 'string') return '';
  const dot = toolName.indexOf('.');
  const normalized = dot >= 0
    ? toolName.slice(0, dot) + '_' + toolName.slice(dot + 1)
    : toolName;
  return normalized.toLowerCase();
}

/**
 * isStructureDocumentTool(toolName): boolean
 * 表格结构类操作（改文档结构，不限于某一片区域）。未知工具返回 false，
 * 由 classifyWriteDemand 保守处理。
 */
export function isStructureDocumentTool(toolName) {
  const normalized = normalizeToolName(toolName);
  const bare = normalized.startsWith('et_') ? normalized.slice(3) : normalized;
  return STRUCTURE_TOOLS.has(bare);
}

function columnToNumber(letters) {
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    const code = letters.charCodeAt(i);
    const digit = code >= 65 && code <= 90 ? code - 64 : code - 96; // A-Z / a-z
    if (digit < 1 || digit > 26) return 0;
    n = n * 26 + digit;
  }
  return n;
}

function numberToColumn(n) {
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/**
 * parseA1Range(address): { r1, c1, r2, c2 } | null
 * 只接受普通 A1 / A1:B2 / $ 前缀引用；整列整行引用（A:A、1:3）与命名区域
 * 返回 null，调用方对 null 保守处理。行/列自动归一为 r1<=r2、c1<=c2。
 */
export function parseA1Range(address) {
  if (typeof address !== 'string') return null;
  const match = A1_RANGE_RE.exec(address.trim());
  if (!match) return null;
  let c1 = columnToNumber(match[1]);
  let r1 = parseInt(match[2], 10);
  let c2 = c1;
  let r2 = r1;
  if (match[3]) {
    c2 = columnToNumber(match[3]);
    r2 = parseInt(match[4], 10);
  }
  if (c1 < 1 || c2 > MAX_COLUMN || r1 < 1 || r2 > MAX_ROW) return null;
  if (r1 > r2) [r1, r2] = [r2, r1];
  if (c1 > c2) [c1, c2] = [c2, c1];
  return { r1, c1, r2, c2 };
}

/**
 * rangesOverlap(a, b): boolean
 * 两个已解析区域是否相交；任一为 null 返回 false。
 */
export function rangesOverlap(a, b) {
  if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return false;
  return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
}

/**
 * normalizeRangeAddress(parsed): string
 * 规范字符串 "A1:C4"；null 或非法输入返回 ''。
 */
export function normalizeRangeAddress(parsed) {
  if (!parsed || typeof parsed !== 'object') return '';
  return `${numberToColumn(parsed.c1)}${parsed.r1}:${numberToColumn(parsed.c2)}${parsed.r2}`;
}

function areaFrom(sheetName, address) {
  const parsed = parseA1Range(address);
  if (!parsed) return null;
  return {
    sheetName,
    range: normalizeRangeAddress(parsed),
    r1: parsed.r1,
    c1: parsed.c1,
    c2: parsed.c2,
    r2: parsed.r2,
  };
}

/**
 * classifyWriteDemand(toolName, input = {}):
 *   { kind: 'document', areas: [], reason: 'structure'|'unaddressed'|'unsupported-range'|'not-spreadsheet' }
 *   { kind: 'area', areas: [{ sheetName, range, r1, c1, r2, c2 }], reason: 'addressed'|'blocks' }
 *
 * 规则：
 *   - 空/未知工具名 → document/unaddressed；
 *   - 结构类表格工具 → document/structure；
 *   - 归一后不以 'et' 开头（非表格宿主）→ document/not-spreadsheet；
 *   - 表格写工具：收集 input.address、input.formulaRanges[].address、
 *     input.blocks[] 的 address 与 formulaRanges[].address（sheetName 分别取
 *     顶层 input.sheetName 或块内 block.sheetName）；
 *     - 一个可锁定目标都没有 → document/unaddressed；
 *     - 任一目标地址不可解析或 sheetName 缺失 → document/unsupported-range；
 *     - 全部可解析 → area 锁；来源含 blocks 时 reason='blocks'，否则 'addressed'。
 */
export function classifyWriteDemand(toolName, input = {}) {
  const normalized = normalizeToolName(toolName);
  if (!normalized) return { kind: 'document', areas: [], reason: 'unaddressed' };
  if (isStructureDocumentTool(normalized)) {
    return { kind: 'document', areas: [], reason: 'structure' };
  }
  if (!normalized.startsWith('et')) {
    return { kind: 'document', areas: [], reason: 'not-spreadsheet' };
  }

  if (input && input.blocks != null && !Array.isArray(input.blocks)) {
    return { kind: 'document', areas: [], reason: 'unsupported-range' };
  }

  // Whole-axis size changes (and structural formatting) affect more cells than their A1 rectangle.
  if (input?.blocks?.some?.(b=>b?.format?.rowHeight!==undefined||b?.format?.columnWidth!==undefined||b?.format?.merge!==undefined||b?.format?.unmerge!==undefined||b?.format?.autofit||b?.format?.autofitColumns||b?.format?.autofitRows)) return {kind:'document',areas:[],reason:'structure'};
  const candidates = []; // { sheetName, address, fromBlocks }
  if (input && typeof input.address === 'string' && input.address.trim() !== '') {
    candidates.push({ sheetName: input.sheetName, address: input.address, fromBlocks: false });
  }
  if (input && Array.isArray(input.formulaRanges)) {
    for (const entry of input.formulaRanges) {
      if (entry && typeof entry.address === 'string' && entry.address.trim() !== '') {
        candidates.push({ sheetName: input.sheetName, address: entry.address, fromBlocks: false });
      }
    }
  }
  if (input && Array.isArray(input.blocks)) {
    for (const block of input.blocks) {
      if (!block || typeof block !== 'object') continue;
      if (typeof block.address === 'string' && block.address.trim() !== '') {
        candidates.push({ sheetName: block.sheetName, address: block.address, fromBlocks: true });
      }
      if (Array.isArray(block.formulaRanges)) {
        for (const entry of block.formulaRanges) {
          if (entry && typeof entry.address === 'string' && entry.address.trim() !== '') {
            candidates.push({ sheetName: block.sheetName, address: entry.address, fromBlocks: true });
          }
        }
      }
    }
  }

  if (candidates.length === 0) {
    return { kind: 'document', areas: [], reason: 'unaddressed' };
  }

  const areas = [];
  let sawBlockSource = false;
  for (const candidate of candidates) {
    const sheetName = typeof candidate.sheetName === 'string' && candidate.sheetName.length > 0
      ? candidate.sheetName
      : '';
    if (!sheetName) return { kind: 'document', areas: [], reason: 'unsupported-range' };
    const area = areaFrom(sheetName, candidate.address);
    if (!area) return { kind: 'document', areas: [], reason: 'unsupported-range' };
    if (candidate.fromBlocks) sawBlockSource = true;
    areas.push(area);
  }

  return { kind: 'area', areas, reason: sawBlockSource ? 'blocks' : 'addressed' };
}

/**
 * demandsConflict(a, b): boolean
 * 任一 'document' 诉求与一切冲突（含另一个 'document'）；
 * 两个 'area' 诉求仅当同一 sheetName（精确、大小写敏感）上的区域相交才冲突。
 */
export function demandsConflict(a, b) {
  const aDocument = !a || a.kind !== 'area';
  const bDocument = !b || b.kind !== 'area';
  if (aDocument || bDocument) return true;
  const aAreas = Array.isArray(a.areas) ? a.areas : [];
  const bAreas = Array.isArray(b.areas) ? b.areas : [];
  for (const left of aAreas) {
    for (const right of bAreas) {
      if (left.sheetName !== right.sheetName) continue;
      if (rangesOverlap(left, right)) return true;
    }
  }
  return false;
}

/**
 * demandSummary(demand): string
 * 稳定的短日志串，如 document(structure)、area(Sheet1!A1:C4)、
 * area(Sheet1!A1:B2 + Sheet2!D4:E9)。
 */
export function demandSummary(demand) {
  if (!demand || typeof demand !== 'object') return 'unknown';
  if (demand.kind === 'area' && Array.isArray(demand.areas) && demand.areas.length > 0) {
    const parts = demand.areas.map((area) => `${area.sheetName}!${area.range}`);
    return `area(${parts.join(' + ')})`;
  }
  return `document(${demand.reason || 'unaddressed'})`;
}
