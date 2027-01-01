// Only the registered local page may supply the bridge origin. Never trust
// storage or window overrides, and fail closed for file/remote pages.
function resolveWpsConnectorBridgeUrl() {
  const origin = String(location.origin || "");
  if (!/^https?:\/\/(?:localhost|127\.0\.0\.1|\[::1\])(?::\d+)?$/i.test(origin)) {
    throw new Error("WPS Connector requires a localhost page origin");
  }
  return origin;
}
const WPS_CONNECTOR_CLIENT_VERSION = "0.4.12";
const WPS_CONNECTOR_CLIENT_BUILD = "20270101-incremental.26";
const WPS_CONNECTOR_SELECTION_PREVIEW_CELL_LIMIT = 256;
const WPS_CONNECTOR_ET_DISPLAY_TEXT_CELL_LIMIT = 256;
const WPS_CONNECTOR_ET_SOURCE_MAX_CELLS = 100000;
const WPS_CONNECTOR_ET_SOURCE_CHUNK_ROWS = 250;
const WPS_CONNECTOR_ET_PROFILE_COLUMN_SAMPLE_LIMIT = 64;
const WPS_CONNECTOR_ET_DIMENSION_COLUMN_LIMIT = 256;
const WPS_CONNECTOR_POLL_INTERVAL_MS = 750;
const WPS_CONNECTOR_WPP_IDLE_POLL_INTERVAL_MS = 15000;
const WPS_CONNECTOR_WPP_ACTIVE_POLL_INTERVAL_MS = 500;
const WPS_CONNECTOR_HEARTBEAT_INTERVAL_MS = 2000;
// Keep transport liveness comfortably below the bridge offline threshold.
const WPS_CONNECTOR_WPP_HEARTBEAT_INTERVAL_MS = 10000;
const WPS_CONNECTOR_BRIDGE_REQUEST_TIMEOUT_MS = 5000;
// 长轮询：服务端在 waitMs 内有命令就立刻返回，没有就挂起到超时。
// 客户端超时必须大于 waitMs，否则会自己把等待中的请求掐断。
const WPS_CONNECTOR_POLL_WAIT_MS = 20000;
const WPS_CONNECTOR_POLL_WAKE_DELAY_MS = 50;
const WPS_CONNECTOR_POLL_MIN_INTERVAL_MS = 250;
const WPS_CONNECTOR_AUTOSTART_DELAY_MS = 3000;
const WPS_CONNECTOR_IDENTITY_REFRESH_INTERVAL_MS = 15000;
// 报"还开着哪些文档"的间隔。文档开关都要靠它才能在面板上反映出来。
const WPS_CONNECTOR_RECONCILE_INTERVAL_MS = 3000;
const WPS_CONNECTOR_WPP_RECONCILE_INTERVAL_MS = 6000;
let wpsConnectorBridgeUrl = resolveWpsConnectorBridgeUrl();
// 本进程的身份。服务端按它判断"哪些会话是这个加载项报的"，
// 文档关掉以后才能只清掉自己报的那几条，不误伤另一个进程（比如 Office 加载项）的会话。
const WPS_CONNECTOR_CLIENT_ID = `wps-client-${wpsConnectorUuid()}`;
let wpsConnectorSessionId = "";
let wpsConnectorCurrentDocumentKey = "";
let wpsConnectorStarted = false;
let wpsConnectorSessionInfo = null;
let wpsConnectorPollTimer = null;
let wpsConnectorHeartbeatTimer = null;
let wpsConnectorPollInFlight = false;
let wpsConnectorHeartbeatInFlight = false;
let wpsConnectorFastPollUntil = 0;
// 轮询观测：只记计数与延迟，不记命令内容，用来对照"改前/改后"的空转次数。
const wpsConnectorPollStats = {
  nextRequests: 0,
  immediateReturns: 0,
  waitedReturns: 0,
  busyReturns: 0,
  commandsHandled: 0,
  wakeCount: 0,
  wakeLatencyMsSum: 0,
  wakeLatencyMsMax: 0,
  errors: 0,
  skippedInFlight: 0,
};
function wpsConnectorPollStatsSnapshot() {
  return {
    ...wpsConnectorPollStats,
    wakeLatencyMsAvg: wpsConnectorPollStats.wakeCount
      ? Math.round(wpsConnectorPollStats.wakeLatencyMsSum / wpsConnectorPollStats.wakeCount)
      : 0,
  };
}
// 单会话单消费者：同一个会话同一时刻只允许挂一个 next 请求。
const wpsConnectorPollInFlightSessions = new Set();
let wpsConnectorStartPromise = null;
let wpsConnectorAutoStartTimer = null;
let wpsConnectorAutoStartScheduled = false;
let wpsConnectorLastIdentityRefreshAt = 0;
let wpsConnectorReconciledHeartbeatAt = new Map();
let wpsConnectorReconcileTimer = null;
let wpsConnectorReconcileInFlight = false;
let wpsConnectorKnownHost = "";
// null means enumeration is not yet trustworthy; an empty array is authoritative.
let wpsConnectorOpenSessionIds = null;
let wpsConnectorEnumerationFailed = false;
const wpsConnectorCommentIdMap = {};
const wpsConnectorRangeIdMap = {};
const wpsConnectorFallbackDocumentKeys = {};
const wpsConnectorDocumentObjectKeys = new WeakMap();

// WPS Windows builds do not expose the browser global consistently. Ribbon
// callbacks must use the same global object as the runtime page without
// assuming that globalThis exists.
function wpsConnectorGlobalObject() {
  if (typeof window !== "undefined") return window;
  if (typeof globalThis !== "undefined") return globalThis;
  return {};
}

function wpsConnectorUuid() {
  if (typeof crypto !== "undefined" && crypto.randomUUID) return crypto.randomUUID();
  return `wps-${Date.now()}-${Math.random().toString(16).slice(2)}`;
}
function wpsConnectorHash(text) {
  let hash = 2166136261;
  for (let i = 0; i < text.length; i += 1) {
    hash ^= text.charCodeAt(i);
    hash = Math.imul(hash, 16777619);
  }
  return (hash >>> 0).toString(36);
}
function wpsConnectorApp() {
  if (typeof Application !== "undefined") return Application;
  if (typeof window !== "undefined" && window.Application) return window.Application;
  throw new Error("WPS Application object is not available.");
}
function wpsConnectorCall(value, ...args) { return typeof value === "function" ? value(...args) : value; }
function wpsConnectorMember(object, name, ...args) {
  if (!object) return "";
  // Do not turn a failed COM/property read into an empty name. Enumeration callers
  // rely on exceptions to fail closed and preserve the last known live-session set.
  const value = object[name];
  return typeof value === "function" ? value.apply(object, args) : value;
}
function wpsConnectorEtAddress(selection) {
  return String(
    wpsConnectorMember(selection, "Address", false, false)
      || wpsConnectorMember(selection, "Address")
      || "",
  );
}
function wpsConnectorEtSelectionShape(selection) {
  const rowCount = Number(wpsConnectorMember(wpsConnectorMember(selection, "Rows"), "Count") || 1);
  const columnCount = Number(wpsConnectorMember(wpsConnectorMember(selection, "Columns"), "Count") || 1);
  const safeRowCount = Number.isFinite(rowCount) && rowCount > 0 ? rowCount : 1;
  const safeColumnCount = Number.isFinite(columnCount) && columnCount > 0 ? columnCount : 1;
  return {
    address: wpsConnectorEtAddress(selection),
    rowCount: safeRowCount,
    columnCount: safeColumnCount,
    cellCount: safeRowCount * safeColumnCount,
  };
}
function wpsConnectorLargeSelectionContext(shape) {
  return {
    ...shape,
    previewSkipped: true,
    textPreview: "大选区已跳过预览，避免 WPS 卡顿",
    warning: "Selection is too large to preview safely; select a smaller range or pass an explicit address to et.read_range.",
  };
}
const WPS_CONNECTOR_ET_PREVIEW_ROW_LIMIT = 4;
const WPS_CONNECTOR_ET_PREVIEW_COLUMN_LIMIT = 6;
const WPS_CONNECTOR_ET_PREVIEW_CHAR_LIMIT = 500;
function wpsConnectorPreviewValues(values) {
  const rows = wpsConnectorNormalizeValues(values).slice(0, WPS_CONNECTOR_ET_PREVIEW_ROW_LIMIT).map((row) => row.slice(0, WPS_CONNECTOR_ET_PREVIEW_COLUMN_LIMIT).map((cell) => String(cell ?? "")).join("\t"));
  return rows.join("\n").slice(0, WPS_CONNECTOR_ET_PREVIEW_CHAR_LIMIT);
}
// 预览是裁剪过的：调用方必须能从返回里看出"这不是全量"，否则会把截断当完整数据。
function wpsConnectorPreviewMeta(values) {
  const matrix = wpsConnectorNormalizeValues(values);
  const rowCount = matrix.length;
  const columnCount = matrix.reduce((max, row) => Math.max(max, Array.isArray(row) ? row.length : 1), 0);
  const previewRowCount = Math.min(rowCount, WPS_CONNECTOR_ET_PREVIEW_ROW_LIMIT);
  const previewColumnCount = Math.min(columnCount, WPS_CONNECTOR_ET_PREVIEW_COLUMN_LIMIT);
  const text = wpsConnectorPreviewValues(values);
  return {
    rowCount,
    columnCount,
    previewRowCount,
    previewColumnCount,
    charLimit: WPS_CONNECTOR_ET_PREVIEW_CHAR_LIMIT,
    truncated: rowCount > previewRowCount || columnCount > previewColumnCount || text.length >= WPS_CONNECTOR_ET_PREVIEW_CHAR_LIMIT,
  };
}

function wpsConnectorColumnName(index) {
  let n = Number(index || 1);
  let name = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    name = String.fromCharCode(65 + rem) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name || "A";
}
function wpsConnectorA1(row, column) {
  return `${wpsConnectorColumnName(column)}${row}`;
}

// ── 矩阵与区域尺寸 ──────────────────────────────────────────────────────
// WPS 对 range.Value2 = 矩阵 的处理是"按区域尺寸截断或铺满"，不是"按矩阵写入"：
//   · 区域比矩阵小 → 多出来的单元格被静默丢掉，还返回成功；
//   · 区域比矩阵大 → 同一个值铺满整个区域。
// 两种都不是调用方想要的结果，所以写入前先把区域对齐到矩阵尺寸。
function wpsConnectorMatrixSize(matrix) {
  const normalized = wpsConnectorNormalizeValues(matrix === undefined || matrix === null ? [[null]] : matrix);
  let columnCount = 0;
  for (const row of normalized) {
    columnCount = Math.max(columnCount, Array.isArray(row) ? row.length : 1);
  }
  return { normalized, rowCount: Math.max(1, normalized.length), columnCount: Math.max(1, columnCount) };
}
function wpsConnectorRangeSize(range) {
  const rows = Number(wpsConnectorMember(wpsConnectorMember(range, "Rows"), "Count"));
  const columns = Number(wpsConnectorMember(wpsConnectorMember(range, "Columns"), "Count"));
  return {
    rowCount: Number.isFinite(rows) && rows > 0 ? rows : 1,
    columnCount: Number.isFinite(columns) && columns > 0 ? columns : 1,
  };
}
function wpsConnectorRangeAnchor(range) {
  const row = Number(wpsConnectorMember(range, "Row"));
  const column = Number(wpsConnectorMember(range, "Column"));
  return {
    row: Number.isFinite(row) && row > 0 ? row : 1,
    column: Number.isFinite(column) && column > 0 ? column : 1,
  };
}
/**
 * 返回一个尺寸与矩阵完全一致的区域。
 * 尺寸本来就一致时原样返回；矩阵比地址区域小时按左上角锚点缩小区域，
 * 并把实际写入地址一起带出去，调用方能在返回值里看到写到了哪里。
 *
 * 矩阵比地址区域大（任一方向）时直接报 ET_RANGE_SIZE_MISMATCH，不写入。
 * WPS 对这种写入是"多出来的行/列静默丢掉、仍返回成功"，而调用方给的
 * address 是它声明要写的范围，替它悄悄扩到别处等于改了它没同意的单元格。
 */
function wpsConnectorRangeForMatrix(sheet, range, matrix, field) {
  const want = wpsConnectorMatrixSize(matrix);
  const have = wpsConnectorRangeSize(range);
  if (have.rowCount === want.rowCount && have.columnCount === want.columnCount) {
    return { range, address: "", resized: false };
  }
  if (want.rowCount > have.rowCount || want.columnCount > have.columnCount) {
    wpsConnectorFail("ET_RANGE_SIZE_MISMATCH", `${field} 是 ${want.rowCount} 行×${want.columnCount} 列，比 address 区域（${have.rowCount} 行×${have.columnCount} 列）大。WPS 会静默丢弃多出的部分，已拒绝写入；请把 address 扩到 ${want.rowCount}×${want.columnCount} 或缩小矩阵。`, {
      field,
      requestedAddress: wpsConnectorMember(range, "Address") || "",
      rangeRowCount: have.rowCount,
      rangeColumnCount: have.columnCount,
      matrixRowCount: want.rowCount,
      matrixColumnCount: want.columnCount,
    });
  }
  const anchor = wpsConnectorRangeAnchor(range);
  const address = `${wpsConnectorA1(anchor.row, anchor.column)}:${wpsConnectorA1(anchor.row + want.rowCount - 1, anchor.column + want.columnCount - 1)}`;
  let resized = null;
  try { resized = sheet.Range(address); } catch {}
  if (!resized) {
    wpsConnectorFail("ET_RANGE_RESIZE_FAILED", `${field} 的尺寸 ${want.rowCount}×${want.columnCount} 与地址区域 ${have.rowCount}×${have.columnCount} 不一致，且无法按 ${address} 重新取区域。`, {
      field, address, requestedAddress: wpsConnectorMember(range, "Address") || "", rowCount: want.rowCount, columnCount: want.columnCount,
    });
  }
  return { range: resized, address, resized: true };
}
/**
 * 要求矩阵与 range 完全同尺寸，否则报 ET_RANGE_SIZE_MISMATCH。
 * 给"整块属性赋值"的矩阵用（如 NumberFormatLocal）：WPS 对这类赋值在尺寸不符时
 * 既不是截断也不是只写左上角，而是把格式铺满/丢行，调用方完全无法预期结果。
 */
function wpsConnectorRequireSameMatrixSize(range, matrix, field) {
  const have = wpsConnectorRangeSize(range);
  const want = wpsConnectorMatrixSize(matrix);
  if (have.rowCount !== want.rowCount || have.columnCount !== want.columnCount) {
    wpsConnectorFail("ET_RANGE_SIZE_MISMATCH", `${field} 是 ${want.rowCount} 行×${want.columnCount} 列，与写入区域（${have.rowCount} 行×${have.columnCount} 列）尺寸不一致。WPS 对整块属性赋值会铺满或丢行，已拒绝写入；请让 ${field} 与写入区域同为 ${have.rowCount}×${have.columnCount}。`, {
      field,
      rangeRowCount: have.rowCount,
      rangeColumnCount: have.columnCount,
      matrixRowCount: want.rowCount,
      matrixColumnCount: want.columnCount,
    });
  }
}
const WPS_CONNECTOR_ET_CHART_TYPE_CONSTANTS = {
  column: 51,
  bar: 57,
  line: 4,
  pie: 5,
  combo: -4152,
  area: 1,
  scatter: -4169,
};
const WPS_CONNECTOR_ET_LEGEND_POSITION_CONSTANTS = {
  top: -4160,
  bottom: -4107,
  left: -4131,
  right: -4152,
};
const WPS_CONNECTOR_ET_SHAPE_TYPE_CONSTANTS = {
  rectangle: 1,
  oval: 9,
  arrow: 33,
  line: 32,
};
class WpsConnectorError extends Error {
  constructor(code, message, details = {}) {
    super(message);
    this.name = "WpsConnectorError";
    this.code = code;
    this.details = details;
  }
}
function wpsConnectorFail(code, message, details = {}) {
  throw new WpsConnectorError(code, message, details);
}
function wpsConnectorValidateAddress(address, field = "address") {
  const text = String(address || "").trim();
  if (!text) wpsConnectorFail("INVALID_ADDRESS", `${field} is required.`, { field });
  if (!/^[A-Za-z]{1,3}\d{1,7}(:[A-Za-z]{1,3}\d{1,7})?$/.test(text)) {
    wpsConnectorFail("INVALID_ADDRESS", `Invalid range address: ${text}`, { field, address: text });
  }
  return text;
}
function wpsConnectorWorksheets() {
  const app = wpsConnectorApp();
  const sheets = app.Worksheets || app.ActiveWorkbook?.Worksheets;
  if (!sheets) wpsConnectorFail("HOST_UNSUPPORTED", "WPS worksheets collection is not available.");
  return sheets;
}
function wpsConnectorWorksheetNames(sheets) {
  const count = Number(wpsConnectorMember(sheets, "Count") || 0);
  const names = [];
  for (let i = 1; i <= count; i += 1) {
    try { names.push(String(wpsConnectorMember(sheets.Item(i), "Name") || "")); } catch {}
  }
  return names.filter(Boolean);
}
function wpsConnectorIsSystemWorksheetName(name) {
  return /^__WPS_.*__$/.test(String(name || ""));
}
function wpsConnectorIsProtectedWorksheetName(name) {
  const text = String(name || "");
  return wpsConnectorIsSystemWorksheetName(text) || /^Sheet1$/i.test(text);
}
function wpsConnectorWorksheetInfos(sheets) {
  const count = Number(wpsConnectorMember(sheets, "Count") || 0);
  const items = [];
  for (let i = 1; i <= count; i += 1) {
    try {
      const sheet = sheets.Item(i);
      const name = String(wpsConnectorMember(sheet, "Name") || "");
      items.push({ index: i, name, system: wpsConnectorIsSystemWorksheetName(name) });
    } catch {}
  }
  return items;
}
function wpsConnectorSheet(input = {}) {
  const app = wpsConnectorApp();
  const sheets = wpsConnectorWorksheets();
  if (!input.sheetName) return app.ActiveSheet;
  let sheet = null;
  try { sheet = sheets.Item(input.sheetName); } catch {}
  if (!sheet) wpsConnectorFail("SHEET_NOT_FOUND", `Worksheet not found: ${input.sheetName}`, { sheetName: input.sheetName, availableSheets: wpsConnectorWorksheetNames(sheets) });
  return sheet;
}
function wpsConnectorRange(input = {}, field = "address") {
  const address = wpsConnectorValidateAddress(input[field], field);
  const sheet = wpsConnectorSheet(input);
  try {
    const range = sheet.Range(address);
    if (!range) wpsConnectorFail("INVALID_ADDRESS", `Range not found: ${address}`, { address, sheetName: input.sheetName || String(wpsConnectorMember(sheet, "Name") || "") });
    return { sheet, range, address };
  } catch (error) {
    if (error?.code) throw error;
    wpsConnectorFail("INVALID_ADDRESS", `Invalid range address: ${address}`, { address, sheetName: input.sheetName || String(wpsConnectorMember(sheet, "Name") || ""), hostMessage: error?.message || String(error) });
  }
}
function wpsConnectorRangeShape(range, values) {
  const normalized = wpsConnectorNormalizeValues(values);
  const rowCount = Number(wpsConnectorMember(wpsConnectorMember(range, "Rows"), "Count") || normalized.length || 1);
  const columnCount = Number(wpsConnectorMember(wpsConnectorMember(range, "Columns"), "Count") || normalized[0]?.length || 1);
  return {
    row: Number(wpsConnectorMember(range, "Row") || 1),
    column: Number(wpsConnectorMember(range, "Column") || 1),
    rowCount,
    columnCount,
    cellCount: Math.max(0, rowCount * columnCount),
  };
}
function wpsConnectorEtAssertReadLimit(shape, input = {}) {
  const requested = Number(input.maxCellCount);
  const limit = Number.isFinite(requested) && requested > 0 ? Math.min(Math.floor(requested), WPS_CONNECTOR_ET_SOURCE_MAX_CELLS) : WPS_CONNECTOR_ET_SOURCE_MAX_CELLS;
  if (shape.cellCount <= limit) return;
  wpsConnectorFail(
    "ET_RANGE_TOO_LARGE",
    `当前选区有 ${shape.cellCount} 个单元格，超过安全上限 ${limit}，为避免 WPS 卡死已停止读取。请缩小选区后重试。`,
    { address: input.address || "", rowCount: shape.rowCount, columnCount: shape.columnCount, cellCount: shape.cellCount, maxCellCount: limit },
  );
}
function wpsConnectorEtReadChunkAddress(shape, rowStart, rowEnd) {
  const start = wpsConnectorA1(shape.row + rowStart, shape.column);
  const end = wpsConnectorA1(shape.row + rowEnd, shape.column + shape.columnCount - 1);
  return `${start}:${end}`;
}
async function wpsConnectorEtReadValues(sheet, range, shape, input = {}) {
  const requestedChunkRows = Number(input.chunkRows);
  const chunkRows = Number.isFinite(requestedChunkRows) && requestedChunkRows > 0
    ? Math.max(1, Math.floor(requestedChunkRows))
    : (shape.cellCount > 25000 ? Math.max(1, Math.floor(20000 / shape.columnCount)) : 0);
  if (!chunkRows || shape.rowCount <= chunkRows) return wpsConnectorNormalizeValues(wpsConnectorMember(range, "Value2"));
  const values = [];
  for (let rowStart = 0; rowStart < shape.rowCount; rowStart += chunkRows) {
    const rowEnd = Math.min(shape.rowCount - 1, rowStart + chunkRows - 1);
    const chunkAddress = wpsConnectorEtReadChunkAddress(shape, rowStart, rowEnd);
    const chunkRange = sheet.Range(chunkAddress);
    const chunk = wpsConnectorEtTryMatrix(wpsConnectorMember(chunkRange, "Value2"), { rowCount: rowEnd - rowStart + 1, columnCount: shape.columnCount });
    if (!chunk) {
      const full = wpsConnectorEtTryMatrix(wpsConnectorMember(range, "Value2"), shape);
      if (!full) wpsConnectorFail("ET_READ_MATRIX_UNAVAILABLE", "Host did not return the requested complete range matrix. Split into smaller explicit ranges.", { address: input.address });
      return full;
    }
    for (const row of chunk) values.push(row);
    if (rowEnd < shape.rowCount - 1) await new Promise((resolve) => setTimeout(resolve, 0));
  }
  return values;
}
function wpsConnectorCanReadEtDisplayText(shape) {
  const cellCount = Math.max(0, Number(shape?.rowCount || 0) * Number(shape?.columnCount || 0));
  return cellCount > 0 && cellCount <= WPS_CONNECTOR_ET_DISPLAY_TEXT_CELL_LIMIT;
}
function wpsConnectorErrorDetails(error, phase = "host") {
  if (error?.code) return { code: error.code, phase, message: error.message || String(error), details: error.details || {} };
  const message = error?.message || String(error);
  let code = "WPS_HOST_ERROR";
  if (/worksheet|sheet/i.test(message) && /not found|不存在|找不到/i.test(message)) code = "SHEET_NOT_FOUND";
  if (/last worksheet|last sheet/i.test(message)) code = "LAST_SHEET_DELETE_REFUSED";
  if (/range|address/i.test(message)) code = "INVALID_ADDRESS";
  if (/required|invalid|missing|address|formula/i.test(message)) code = "INVALID_ARGUMENT";
  if (/not supported|unsupported|not a function|undefined|null/i.test(message)) code = "HOST_UNSUPPORTED";
  return { code, phase, message };
}
function wpsConnectorFormatBoolean(value) {
  const text = String(value).toLowerCase();
  if (value === true || value === -1 || value === 1 || text === "true" || text === "1" || text === "-1") return true;
  if (value === false || value === 0 || text === "false" || text === "0") return false;
  return undefined;
}
function wpsConnectorUnderlineFormat(value) {
  if (value === undefined || value === null || value === "") return undefined;
  const numeric = Number(value);
  if (Number.isFinite(numeric)) {
    if (numeric === 9999999) return undefined;
    return numeric !== 0 && numeric !== -4142;
  }
  const text = String(value).trim().toLowerCase();
  if (!text || /none|false|off/.test(text)) return false;
  if (/true|single|double|underline/.test(text)) return true;
  return undefined;
}
function wpsConnectorNumericFormat(value, options = {}) {
  const numeric = Number(value);
  if (!Number.isFinite(numeric) || numeric === 9999999) return undefined;
  if (options.min !== undefined && numeric < options.min) return undefined;
  return numeric;
}
function wpsConnectorReadFormats(range, includeTopLeft = true, options = {}) {
  const out = {};
  try { out.numberFormat = String(wpsConnectorMember(range, "NumberFormatLocal") || wpsConnectorMember(range, "NumberFormat") || ""); } catch {}
  try {
    const farEast = String(wpsConnectorMember(range.Font, "NameFarEast") || "");
    if (farEast) { out.fontNameFarEast = farEast; out.fontName = farEast; }
  } catch {}
  try {
    const name = String(wpsConnectorMember(range.Font, "Name") || "");
    if (name) out.fontName = out.fontName || name;
  } catch {}
  try {
    const ascii = String(wpsConnectorMember(range.Font, "NameAscii") || "");
    if (ascii) out.fontNameAscii = ascii;
  } catch {}
  try { out.fontSize = Number(wpsConnectorMember(range.Font, "Size") || 0) || undefined; } catch {}
  try {
    const bold = wpsConnectorFormatBoolean(wpsConnectorMember(range.Font, "Bold"));
    if (bold !== undefined) out.bold = bold;
  } catch {}
  try {
    const italic = wpsConnectorFormatBoolean(wpsConnectorMember(range.Font, "Italic"));
    if (italic !== undefined) out.italic = italic;
  } catch {}
  try {
    const underline = wpsConnectorUnderlineFormat(wpsConnectorMember(range.Font, "Underline"));
    if (underline !== undefined) out.underline = underline;
  } catch {}
  try { out.fontColor = wpsConnectorMember(range.Font, "Color"); } catch {}
  try { out.fillColor = wpsConnectorMember(range.Interior, "Color"); } catch {}
  try { out.horizontalAlignment = wpsConnectorMember(range, "HorizontalAlignment"); } catch {}
  try { out.verticalAlignment = wpsConnectorMember(range, "VerticalAlignment"); } catch {}
  try {
    const wrapText = wpsConnectorFormatBoolean(wpsConnectorMember(range, "WrapText"));
    if (wrapText !== undefined) out.wrapText = wrapText;
  } catch {}
  for (const [field, property, options] of [
    ["indentLevel", "IndentLevel", { min: 0 }],
    ["leftIndent", "LeftIndent", {}],
    ["firstLineIndent", "FirstLineIndent", {}],
    ["rightIndent", "RightIndent", {}],
  ]) {
    try {
      const value = wpsConnectorNumericFormat(wpsConnectorMember(range, property), options);
      if (value !== undefined) out[field] = value;
    } catch {}
  }
  try { out.rowHeight = Number(wpsConnectorMember(range, "RowHeight") || 0) || undefined; } catch {}
  try { out.columnWidth = Number(wpsConnectorMember(range, "ColumnWidth") || 0) || undefined; } catch {}
  try {
    const borders = wpsConnectorMember(range, "Borders");
    const aggregateStyle = wpsConnectorMember(borders, "LineStyle");
    const aggregateColor = wpsConnectorMember(borders, "Color");
    const active = (value) => value !== undefined && value !== null && value !== "" && value !== false && Number(value) !== 0 && Number(value) !== 9999999;
    if (active(aggregateStyle)) out.borderLineStyle = aggregateStyle;
    if (aggregateColor !== undefined && aggregateColor !== null && aggregateColor !== "") out.borderColor = aggregateColor;
    if (options.includeBorderItems !== false) {
      const items = [];
      for (let index = 1; index <= 12; index += 1) {
        let border = null;
        try { border = typeof borders?.Item === "function" ? borders.Item(index) : null; } catch {}
        if (!border) continue;
        const lineStyle = wpsConnectorMember(border, "LineStyle");
        if (!active(lineStyle)) continue;
        items.push({ index, lineStyle, lineWidth: wpsConnectorMember(border, "Weight"), color: wpsConnectorMember(border, "Color") });
        if (out.borderLineStyle === undefined) out.borderLineStyle = lineStyle;
        if (out.borderColor === undefined) out.borderColor = wpsConnectorMember(border, "Color");
      }
      if (items.length) { out.border = true; out.borderItems = items; }
    } else if (active(aggregateStyle)) {
      out.border = true;
    }
  } catch {}
  try {
    const cell = wpsConnectorEtCellAt(range, 1, 1);
    if (includeTopLeft && cell) out.topLeft = wpsConnectorReadFormats(cell, false);
  } catch {}
  return out;
}
function wpsConnectorEtFormatHasValue(format = {}) {
  return Object.entries(format || {}).some(([key, value]) => {
    if (key === "topLeft") return false;
    if (value === undefined || value === null || value === "") return false;
    if (Array.isArray(value)) return value.length > 0;
    return true;
  });
}
function wpsConnectorEtFormatFieldReadable(field, value) {
  if (value === undefined || value === null) return false;
  if (field === "wrapText") return typeof value === "boolean" || value === 0 || value === 1 || value === -1;
  if (["indentLevel", "leftIndent", "firstLineIndent", "rightIndent"].includes(field) && Number(value) === 9999999) return false;
  return String(value) !== "";
}
function wpsConnectorEtMemberPath(object, path) {
  return String(path || "").split(".").filter(Boolean).reduce((current, key) => current == null ? undefined : wpsConnectorMember(current, key), object);
}
function wpsConnectorEtReadProfileExactFields(range, shape, worksheet = null, samples = new Map(), sampleCells = []) {
  const fields = [
    ["numberFormat", ["NumberFormatLocal", "NumberFormat"]],
    ["fontName", ["Font.Name"]],
    ["fontSize", ["Font.Size"]],
    ["bold", ["Font.Bold"]],
    ["fontColor", ["Font.Color"]],
    ["fillColor", ["Interior.Color"]],
    ["horizontalAlignment", ["HorizontalAlignment"]],
    ["verticalAlignment", ["VerticalAlignment"]],
    ["wrapText", ["WrapText"]],
    ["italic", ["Font.Italic"]],
    ["underline", ["Font.Underline"]],
    ["indentLevel", ["IndentLevel"]],
    ["leftIndent", ["LeftIndent"]],
    ["firstLineIndent", ["FirstLineIndent"]],
    ["rightIndent", ["RightIndent"]],
  ];
  const result = {};
  // A profile only promises representative header/body styles. Reading every
  // property from every cell defeats that contract and can block WPS for a
  // large range, so exact fields are taken from the already sampled cells.
  for (const [field] of fields) {
    const matrix = Array.from({ length: shape.rowCount }, () => Array(shape.columnCount).fill(""));
    let readable = false;
    for (const { row, column } of sampleCells) {
      const value = samples.get(`${row}:${column}`)?.[field];
      if (!wpsConnectorEtFormatFieldReadable(field, value)) continue;
      matrix[row][column] = value;
      readable = true;
    }
    if (readable) result[field] = matrix;
  }
  return result;
}
function wpsConnectorEtCellCoordinatesMatch(cell, row, column) {
  const actualRow = Number(wpsConnectorMember(cell, "Row"));
  const actualColumn = Number(wpsConnectorMember(cell, "Column"));
  if (!Number.isFinite(actualRow) || !Number.isFinite(actualColumn)) return true;
  return actualRow === row && actualColumn === column;
}
function wpsConnectorEtCellAt(range, row, column, worksheet = null, origin = null) {
  const relativeRow = Math.max(1, Number(row) || 1);
  const relativeColumn = Math.max(1, Number(column) || 1);
  const startRow = origin?.startRow || Number(wpsConnectorMember(range, "Row")) || 1;
  const startColumn = origin?.startColumn || Number(wpsConnectorMember(range, "Column")) || 1;
  const absoluteRow = startRow + relativeRow - 1;
  const absoluteColumn = startColumn + relativeColumn - 1;
  const absoluteAddress = wpsConnectorA1(absoluteRow, absoluteColumn);
  const absoluteAttempts = [
    () => worksheet && wpsConnectorMember(worksheet, "Range", absoluteAddress),
    () => worksheet && typeof worksheet.Range === "function" ? worksheet.Range(absoluteAddress) : null,
    () => worksheet && wpsConnectorMember(worksheet, "Cells", absoluteRow, absoluteColumn),
    () => worksheet && wpsConnectorMember(wpsConnectorSafeGet(worksheet, "Cells"), "Item", absoluteRow, absoluteColumn),
  ];
  for (const attempt of absoluteAttempts) {
    try {
      const cell = attempt();
      if (cell && wpsConnectorEtCellCoordinatesMatch(cell, absoluteRow, absoluteColumn)) return cell;
    } catch {}
  }
  const cells = wpsConnectorSafeGet(range, "Cells");
  for (const attempt of [
    () => wpsConnectorMember(range, "Cells", relativeRow, relativeColumn),
    () => wpsConnectorMember(cells, "Item", relativeRow, relativeColumn),
    () => wpsConnectorMember(cells, "Item", relativeRow),
    () => wpsConnectorMember(range, "Item", relativeRow, relativeColumn),
  ]) {
    try {
      const cell = attempt();
      if (cell && wpsConnectorEtCellCoordinatesMatch(cell, absoluteRow, absoluteColumn)) return cell;
    } catch {}
  }
  return null;
}
function wpsConnectorEtRangeMatrix(range, shape, reader, worksheet = null) {
  const matrix = [];
  for (let row = 1; row <= shape.rowCount; row += 1) {
    const values = [];
    for (let column = 1; column <= shape.columnCount; column += 1) {
      const cell = wpsConnectorEtCellAt(range, row, column, worksheet);
      try { values.push(reader(cell, row, column)); } catch { values.push(null); }
    }
    matrix.push(values);
  }
  return matrix;
}
function wpsConnectorEtTryMatrix(value, shape) {
  const matrix = wpsConnectorNormalizeValues(value);
  if (matrix.length !== shape.rowCount || matrix.some((row) => !Array.isArray(row) || row.length !== shape.columnCount)) return null;
  return matrix.map((row) => row.slice());
}
// ET fontName is the spreadsheet's generic native Font.Name. Script-specific
// NameAscii/NameFarEast are diagnostic only: they are not proof that XLSX's
// generic font changed. On a real WPS build both the getter and the setter
// silently failed. Fail closed before any write when baseline is unavailable.
function wpsConnectorEtConcreteFontName(v){return typeof v==="string"&&v.trim()!==""&&v.trim()!=="9999999";}
function wpsConnectorEtReadNativeFontNames(range,sheet){
  const started=Date.now(),shape=wpsConnectorRangeShape(range,[[null]]);
  const total=shape.rowCount*shape.columnCount;
  const outcome=(names,checked,reason)=>({names,checked,total,reason,elapsedMs:Date.now()-started});
  if(!Number.isInteger(total)||total<1||total>1000)return outcome(null,0,"font_target_too_large");
  let raw;
  try{raw=wpsConnectorEtMemberPath(range,"Font.Name");}catch{}
  const matrix=wpsConnectorEtTryMatrix(raw,shape);
  if(matrix&&matrix.every(row=>row.every(wpsConnectorEtConcreteFontName)))return outcome(matrix,total,null);
  // Mixed ranges may not expose one aggregate name. Read the exact cells, with
  // a bounded budget. A native single property call itself cannot be cancelled.
  const names=[];let checked=0;
  for(let r=0;r<shape.rowCount;r++){
    const row=[];names.push(row);
    for(let c=0;c<shape.columnCount;c++){
      if(Date.now()-started>=2500)return outcome(null,checked,"font_read_budget_reached");
      let value;try{
        const cell=wpsConnectorEtCellAt(range,r+1,c+1,sheet,{startRow:shape.row,startColumn:shape.column});
        if(cell)value=wpsConnectorEtMemberPath(cell,"Font.Name");
      }catch{}
      if(!wpsConnectorEtConcreteFontName(value))return outcome(null,checked,"native_font_name_unavailable");
      row.push(value);checked++;
    }
  }
  return outcome(names,checked,null);
}
function wpsConnectorEtRequireNativeFontName(range,sheet,address,expected,phase="preflight"){
  const evidence=wpsConnectorEtReadNativeFontNames(range,sheet);
  if(!evidence.names)wpsConnectorFail(phase==="preflight"?"PLAN_FONT_NAME_UNSUPPORTED":"WRITE_VERIFICATION_UNAVAILABLE",
    phase==="preflight"?"Cannot prove generic Font.Name through this WPS host. Omit fontName or use a separately reviewed native workflow. No write in preflight.":"Native generic Font.Name is unreadable after write; do not retry blindly.",
    {address,field:"fontName",property:"Font.Name",expected,checked:evidence.checked,total:evidence.total,reason:evidence.reason,elapsedMs:evidence.elapsedMs,possiblyApplied:phase!=="preflight"});
  return evidence;
}
function wpsConnectorEtVerifyNativeFontName(range,sheet,address,expected){
  const evidence=wpsConnectorEtRequireNativeFontName(range,sheet,address,expected,"readback");
  const matches=evidence.names.every(row=>row.every(name=>name.trim().toLowerCase()===String(expected).trim().toLowerCase()));
  if(!matches)wpsConnectorFail("WRITE_NOT_APPLIED","Native generic Font.Name did not match after assignment. No automatic font retry.",{address,field:"fontName",property:"Font.Name",expected,actual:evidence.names.slice(0,5).map(r=>r.slice(0,5)),checked:evidence.checked,total:evidence.total,possiblyApplied:true});
  return {ok:true,property:"Font.Name",checkedCells:evidence.checked,requested:expected};
}
function wpsConnectorEtReadPropertyMatrix(range, shape, properties, options = {}, worksheet = null) {
  for (const property of properties) {
    let raw;
    try { raw = wpsConnectorEtMemberPath(range, property); } catch { raw = undefined; }
    const matrix = wpsConnectorEtTryMatrix(raw, shape);
    // A scalar undefined is [[undefined]] for 1×1. It is not readback.
    if (matrix && matrix.every(row=>row.every(v=>v!==undefined&&v!==null&&v!==""&&Number(v)!==9999999))) return matrix;
    if (options.fillScalar && shape.rowCount * shape.columnCount > 1 && raw !== undefined && raw !== null && !Array.isArray(raw)) {
      return Array.from({ length: shape.rowCount }, () => Array.from({ length: shape.columnCount }, () => raw));
    }
  }
  if (options.cellFallback === false) return null;
  const matrix = Array.from({ length: shape.rowCount }, () => Array(shape.columnCount).fill(options.emptyValue ?? ""));
  for (let row = 0; row < shape.rowCount; row += 1) for (let column = 0; column < shape.columnCount; column += 1) {
    const cell = wpsConnectorEtCellAt(range, row + 1, column + 1, worksheet);
    for (const property of properties) {
      try {
        const value = cell ? wpsConnectorEtMemberPath(cell, property) : undefined;
        if (value !== undefined && value !== null && value !== "" && Number(value)!==9999999) { matrix[row][column] = value; break; }
      } catch {}
    }
  }
  return matrix;
}
function wpsConnectorEtDisplayValue(value, format = {}, rawText) {
  const hostText = rawText === undefined || rawText === null ? "" : String(rawText);
  // 错误单元格（#DIV/0! 等）在 Value2 上是 null，只有宿主 Text 有内容：不能丢成空串。
  if (value === null || value === undefined) return hostText;
  const pattern = String(format.numberFormat || "");
  const numericValue = typeof value === "number"
    ? value
    : typeof value === "string" && /^[-+]?\d+(?:\.\d+)?$/.test(value.trim())
      ? Number(value)
      : NaN;
  if (!Number.isFinite(numericValue)) return hostText || String(value);
  if (!pattern || /^general$/i.test(pattern) || pattern === "@") return hostText || String(value);
  // Date/time formats are host-specific. Keep the host-rendered text when it
  // is available instead of guessing the workbook's locale or date system.
  if (/[ymdhHs]/i.test(pattern) && !/[#0]/.test(pattern)) return hostText || String(value);
  const section = pattern.split(";")[numericValue < 0 ? 1 : numericValue === 0 ? 2 : 0] || pattern.split(";")[0];
  const percent = section.includes("%");
  const numeric = section.match(/[0#?][0#?,]*(?:\.[0#?]+)?/);
  if (!numeric) return hostText || String(value);
  const token = numeric[0];
  const decimal = token.includes(".") ? token.split(".")[1].replace(/[^0#?]/g, "").length : 0;
  const grouping = token.split(".")[0].includes(",");
  const scaled = percent ? numericValue * 100 : numericValue;
  const formatted = scaled.toLocaleString("en-US", { useGrouping: grouping, minimumFractionDigits: decimal, maximumFractionDigits: decimal });
  const literal = (text) => text
    .replace(/_.|\*.|\\/g, "")
    .replace(/"([^"]*)"/g, "$1")
    .replace(/[0#?,.]+/, "");
  const prefix = literal(section.slice(0, numeric.index));
  const suffix = literal(section.slice(numeric.index + token.length)).replace(/%/g, "");
  const negative = numericValue < 0 && !section.includes("(") && !formatted.startsWith("-") ? "-" : "";
  const wrappedPrefix = prefix.replace(/[()]/g, "");
  const wrappedSuffix = suffix.replace(/[()]/g, "");
  const wrapped = numericValue < 0 && section.includes("(") ? `(${wrappedPrefix}${formatted.replace(/^-/, "")}${wrappedSuffix})` : formatted;
  return `${prefix}${negative}${wrapped}${percent ? "%" : ""}${suffix}`;
}
function wpsConnectorEtReadFormatProfile(range, shape, values, input = {}, worksheet = null) {
  const profileReadOptions = { includeBorderItems: false };
  const aggregate = wpsConnectorReadFormats(range, false, profileReadOptions);
  const requestedHeaderRows = Number(input.formatProfileHeaderRows ?? 1);
  const headerRows = Math.min(shape.rowCount, Math.max(1, Number.isFinite(requestedHeaderRows) ? Math.floor(requestedHeaderRows) : 1));
  const sampleRows = [...Array.from({ length: headerRows }, (_, index) => index), ...(shape.rowCount > headerRows ? [headerRows] : [])];
  const samples = new Map();
  const formatWarnings = [];
  // WPS is much slower when every field is read from every sampled cell. A
  // header anchor plus one body cell per column preserves the row/column style
  // profile without turning a normal table read into hundreds of COM calls.
  const sampleCells = [];
  for (const row of sampleRows) {
    const columnLimit = Math.min(shape.columnCount, WPS_CONNECTOR_ET_PROFILE_COLUMN_SAMPLE_LIMIT);
    const columns = row < headerRows && shape.rowCount > headerRows
      ? [0]
      : Array.from({ length: columnLimit }, (_, index) => index);
    for (const column of columns) sampleCells.push({ row, column });
  }
  for (const { row, column } of sampleCells) {
    const cell = wpsConnectorEtCellAt(range, row + 1, column + 1, worksheet);
    const format = cell ? wpsConnectorReadFormats(cell, false, profileReadOptions) : {};
    if (!cell) formatWarnings.push({ row: row + 1, column: column + 1, code: "CELL_FORMAT_UNREADABLE", message: `Unable to read the absolute cell ${wpsConnectorA1(shape.row + row, shape.column + column)}.` });
    else if (!wpsConnectorEtFormatHasValue(format)) formatWarnings.push({ row: row + 1, column: column + 1, code: "CELL_FORMAT_EMPTY", message: `The sampled cell ${wpsConnectorA1(shape.row + row, shape.column + column)} returned no readable format fields.` });
    samples.set(`${row}:${column}`, { ...aggregate, ...format });
  }
  // Keep the compact style profile for speed, but read the fields that are
  // otherwise visibly lost when Excel/WPS uses mixed or General formatting.
  // Range properties are used first and the helper falls back to cells only
  // when the host does not expose a matrix.
  const exactFields = wpsConnectorEtReadProfileExactFields(range, shape, worksheet, samples, sampleCells);
  const bodyRow = shape.rowCount > headerRows ? headerRows : Math.max(0, headerRows - 1);
  const cells = Array.from({ length: shape.rowCount }, (_, row) => Array.from({ length: shape.columnCount }, (_, column) => {
    const profile = { ...(samples.get(`${row < headerRows ? row : bodyRow}:${row < headerRows ? 0 : column}`) || aggregate) };
    for (const [field, matrix] of Object.entries(exactFields)) {
      const value = matrix?.[row]?.[column];
      if (wpsConnectorEtFormatFieldReadable(field, value)) profile[field] = value;
    }
    return profile;
  }));
  const includeDisplayText = input.includeDisplayText === true && wpsConnectorCanReadEtDisplayText(shape);
  const bulkText = includeDisplayText ? wpsConnectorEtTryMatrix(wpsConnectorMember(range, "Text"), shape) : null;
  const displayText = bulkText
    ? bulkText.map((row, rowIndex) => row.map((value, columnIndex) => wpsConnectorEtDisplayValue(values?.[rowIndex]?.[columnIndex], cells[rowIndex]?.[columnIndex], value)))
    : includeDisplayText
      ? values.map((row, rowIndex) => row.map((value, columnIndex) => wpsConnectorEtDisplayValue(value, cells[rowIndex]?.[columnIndex], undefined)))
      : undefined;
  return { version: 2, rowCount: shape.rowCount, columnCount: shape.columnCount, cells, displayText, displayTextSkipped: input.includeDisplayText === true && !includeDisplayText, readStrategy: "profile", exactFields: Object.keys(exactFields), sampleRows: sampleRows.map((row) => row + 1), sampleCount: samples.size, sampledCells: sampleCells.map(({ row, column }) => ({ row: row + 1, column: column + 1 })), formatWarnings, formatQuality: formatWarnings.length ? "partial" : "profile" };
}
function wpsConnectorEtReadDimensions(range, shape, options = {}) {
  const rowHeights = [];
  const columnWidths = [];
  const rows = wpsConnectorSafeGet(range, "Rows");
  const columns = wpsConnectorSafeGet(range, "Columns");
  const rowIndexes = Array.isArray(options.rowIndexes) && options.rowIndexes.length
    ? options.rowIndexes
    : Array.from({ length: shape.rowCount }, (_, index) => index + 1);
  const requestedColumnIndexes = Array.isArray(options.columnIndexes) && options.columnIndexes.length
    ? options.columnIndexes
    : Array.from({ length: shape.columnCount }, (_, index) => index + 1);
  const columnIndexes = requestedColumnIndexes.slice(0, Math.min(WPS_CONNECTOR_ET_DIMENSION_COLUMN_LIMIT, requestedColumnIndexes.length));
  for (const row of rowIndexes) {
    const item = wpsConnectorSafeGet(rows, "Item", row);
    const height = Number(wpsConnectorSafeGet(item, "Height"));
    if (Number.isFinite(height) && height > 0) rowHeights.push({ row, height });
  }
  for (const column of columnIndexes) {
    const item = wpsConnectorSafeGet(columns, "Item", column);
    const width = Number(wpsConnectorSafeGet(item, "Width"));
    const columnWidth = Number(wpsConnectorSafeGet(item, "ColumnWidth"));
    if ((Number.isFinite(width) && width > 0) || (Number.isFinite(columnWidth) && columnWidth > 0)) {
      columnWidths.push({ column, width: Number.isFinite(width) && width > 0 ? width : columnWidth, columnWidth });
    }
  }
  return { rowHeights, columnWidths, columnWidthsSkipped: Math.max(0, requestedColumnIndexes.length - columnIndexes.length) };
}
function wpsConnectorSetMatrixProperty(range, prop, matrix) {
  if (matrix === undefined || matrix === null) return false;
  range[prop] = wpsConnectorNormalizeValues(matrix);
  return true;
}

// 公式整块赋值的能力与部分提交保护：
// 第一次整块赋值失败即判定本平台不支持二维 Formula，之后直接走逐格兼容路径；
// 失败后先读回判定是否已经部分提交，只补写未生效的格子，绝不整块重放。
const wpsConnectorEtFormulaState = {
  matrixSupported: null,
  lastError: "",
  matrixFailures: 0,
  partialCommits: 0,
  repairedCells: 0,
  repairFailures: 0,
  unverifiedFailures: 0,
};
function wpsConnectorEtFormulaDiagnosticsSnapshot() {
  return { ...wpsConnectorEtFormulaState };
}
function wpsConnectorEtFormulaPendingCells(target, shape, r0, c0, height, width, rect) {
  let actual;
  try {
    const raw = wpsConnectorMember(target, "Formula") || wpsConnectorMember(target, "FormulaLocal");
    actual = wpsConnectorNormalizeValues(raw);
  } catch {
    // 读回也失败：无法判定是否已部分提交，交给调用方按"未写入"处理，不盲目重放。
    return null;
  }
  const pending = [];
  for (let r = 0; r < height; r += 1) {
    const actualRow = Array.isArray(actual[r]) ? actual[r] : [];
    for (let c = 0; c < width; c += 1) {
      const expected = rect[r][c];
      if (!(typeof expected === "string" && expected.trim())) continue;
      if (wpsConnectorEtNormalizeFormulaText(expected) === wpsConnectorEtNormalizeFormulaText(actualRow[c])) continue;
      pending.push({ row: shape.row + r0 + r, column: shape.column + c0 + c, formula: expected });
    }
  }
  return pending;
}

function wpsConnectorApplyFormulaMatrix(sheet, range, formulas) {
  if (!formulas) return false;
  const matrix = wpsConnectorNormalizeValues(formulas);
  const shape = wpsConnectorRangeShape(range, matrix);
  const grid = matrix.map((row) => {
    const cells = Array.isArray(row) ? row : [row];
    return cells.map((cell) => typeof cell === "string" && cell.trim().length > 0);
  });
  const rowCount = grid.length;
  const columnCount = rowCount ? Math.max(...grid.map((row) => row.length)) : 0;
  if (!rowCount || !columnCount) return false;
  const visited = grid.map((row) => row.map(() => false));
  const assignRectangle = (r0, c0, height, width) => {
    const start = wpsConnectorA1(shape.row + r0, shape.column + c0);
    const end = wpsConnectorA1(shape.row + r0 + height - 1, shape.column + c0 + width - 1);
    const rect = [];
    for (let r = r0; r < r0 + height; r += 1) {
      const row = [];
      for (let c = c0; c < c0 + width; c += 1) row.push((Array.isArray(matrix[r]) ? matrix[r] : [matrix[r]])[c]);
      rect.push(row);
    }
    const target = height === 1 && width === 1 ? sheet.Range(start) : sheet.Range(`${start}:${end}`);
    if (wpsConnectorEtFormulaState.matrixSupported !== false) {
      try {
        // One COM property set for the whole contiguous rectangle (dense fill or a formula column).
        target.Formula = height === 1 && width === 1 ? rect[0][0] : rect;
        wpsConnectorEtFormulaState.matrixSupported = true;
        return true;
      } catch (error) {
        wpsConnectorEtFormulaState.matrixSupported = false;
        wpsConnectorEtFormulaState.matrixFailures += 1;
        wpsConnectorEtFormulaState.lastError = String(error?.message || error);
        const pending = wpsConnectorEtFormulaPendingCells(target, shape, r0, c0, height, width, rect);
        if (pending === null) {
          wpsConnectorEtFormulaState.unverifiedFailures += 1;
          return false;
        }
        if (!pending.length) {
          // 整块赋值其实已经全部生效，只是宿主报了错：不重放。
          wpsConnectorEtFormulaState.partialCommits += 1;
          return true;
        }
        for (const cell of pending) {
          try {
            sheet.Range(wpsConnectorA1(cell.row, cell.column)).Formula = cell.formula;
            wpsConnectorEtFormulaState.repairedCells += 1;
          } catch {
            wpsConnectorEtFormulaState.repairFailures += 1;
          }
        }
        return true;
      }
    }
    // 已知本平台不支持二维赋值：直接走逐格兼容路径，不再重复试错。
    for (let r = r0; r < r0 + height; r += 1) {
      for (let c = c0; c < c0 + width; c += 1) {
        try {
          sheet.Range(wpsConnectorA1(shape.row + r, shape.column + c)).Formula = rect[r - r0][c - c0];
        } catch {
          wpsConnectorEtFormulaState.repairFailures += 1;
        }
      }
    }
    return true;
  };
  let applied = false;
  // Greedy maximal rectangles over non-empty formula cells: a 1000-row formula column becomes
  // one 1000×1 assignment instead of 1000 per-cell assignments.
  for (let r = 0; r < rowCount; r += 1) {
    for (let c = 0; c < columnCount; c += 1) {
      if (!grid[r][c] || visited[r][c]) continue;
      let width = 0;
      while (c + width < columnCount && grid[r][c + width] && !visited[r][c + width]) width += 1;
      let height = 1;
      while (r + height < rowCount) {
        let full = true;
        for (let k = 0; k < width; k += 1) {
          if (!grid[r + height]?.[c + k] || visited[r + height][c + k]) { full = false; break; }
        }
        if (!full) break;
        height += 1;
      }
      for (let rr = r; rr < r + height; rr += 1) {
        for (let cc = c; cc < c + width; cc += 1) visited[rr][cc] = true;
      }
      if (assignRectangle(r, c, height, width)) applied = true;
    }
  }
  return applied;
}

function wpsConnectorLeadingEqualsToFormulas(values) {
  const formulas = [];
  const normalized = wpsConnectorNormalizeValues(values);
  let found = false;
  for (const row of normalized) {
    const out = [];
    for (const cell of row) {
      if (typeof cell === "string" && cell.startsWith("=")) { out.push(cell); found = true; }
      else out.push("");
    }
    formulas.push(out);
  }
  return found ? formulas : null;
}

function wpsConnectorDetectHost(app) {
  try { if (app.ActiveWorkbook || app.ActiveSheet || app.Workbooks) return "et"; } catch {}
  try { if (app.ActiveDocument || app.Documents) return "wpp"; } catch {}
  return "wps";
}
/** 取出某个文字文档的身份信息。document 是宿主里的 Document 对象。 */
function wpsConnectorWppDocumentIdentityOf(document) {
  return {
    name: String(wpsConnectorCall(document?.Name) || wpsConnectorCall(document?.FullName) || ""),
    fullPath: String(wpsConnectorCall(document?.FullName) || ""),
    windowTitle: String(wpsConnectorCall(document?.Name) || ""),
    runtimeKey: wpsConnectorRuntimeDocumentKey("wpp", document),
  };
}
function wpsConnectorDocumentIdentity(app, host) {
  try {
    if (host === "et") {
      const workbook = app.ActiveWorkbook;
      return wpsConnectorEtWorkbookIdentity(workbook, app.ActiveSheet);
    }
    if (host === "wpp") {
      let document = app.ActiveDocument;
      if (!document) {
        const documents = app.Documents;
        const count = Number(wpsConnectorMember(documents, "Count") || 0);
        if (count === 1) document = wpsConnectorMember(documents, "Item", 1) || documents?.Item?.(1);
      }
      return wpsConnectorWppDocumentIdentityOf(document);
    }
  } catch (error) {
    return { name: "", error: error.message };
  }
  return { name: "" };
}
function wpsConnectorEtWorkbookIdentity(workbook, sheet) {
  return {
    name: String(wpsConnectorCall(workbook?.Name) || wpsConnectorCall(workbook?.FullName) || ""),
    fullPath: String(wpsConnectorCall(workbook?.FullName) || ""),
    windowTitle: String(wpsConnectorCall(workbook?.Name) || ""),
    sheetName: String(wpsConnectorCall(sheet?.Name) || ""),
    runtimeKey: wpsConnectorRuntimeDocumentKey("et", workbook),
  };
}
function wpsConnectorRuntimeDocumentKey(host, documentObject) {
  if (documentObject && (typeof documentObject === "object" || typeof documentObject === "function")) {
    if (!wpsConnectorDocumentObjectKeys.has(documentObject)) wpsConnectorDocumentObjectKeys.set(documentObject, `${host}::runtime-${wpsConnectorUuid()}`);
    return wpsConnectorDocumentObjectKeys.get(documentObject);
  }
  return "";
}
function wpsConnectorDocumentKey(host, identity) {
  const savedPath = identity?.fullPath || identity?.url || "";
  if (savedPath) return String(savedPath);
  const stable = identity?.runtimeKey || identity?.windowTitle || identity?.name || identity?.caption || identity?.title || "";
  if (stable) return `${host}::${stable}`;
  wpsConnectorFallbackDocumentKeys[host] ||= `${host}::${wpsConnectorUuid()}`;
  return wpsConnectorFallbackDocumentKeys[host];
}
function wpsConnectorActiveContext(app, host) {
  try {
    if (host === "et") {
      const selection = app.Selection;
      const shape = wpsConnectorEtSelectionShape(selection);
      if (shape.cellCount > WPS_CONNECTOR_SELECTION_PREVIEW_CELL_LIMIT) {
        return { sheetName: String(wpsConnectorCall(app.ActiveSheet?.Name) || ""), ...wpsConnectorLargeSelectionContext(shape) };
      }
      const values = wpsConnectorMember(selection, "Value2");
      const text = String(wpsConnectorMember(selection, "Text") || "");
      return {
        sheetName: String(wpsConnectorCall(app.ActiveSheet?.Name) || ""),
        ...shape,
        previewSkipped: false,
        textPreview: text || wpsConnectorPreviewValues(values),
      };
    }
    if (host === "wpp") {
      // Keep Writer heartbeat lightweight. Reading selection.Text/range.Text after table
      // insertion can block the WPS Writer editing thread and make typing/Enter laggy.
      return { lightweight: true, textPreview: "WPS 文字在线；选区按需读取", length: 0, previewSkipped: true };
    }
  } catch (error) {
    return { error: error.message };
  }
  return null;
}
// 插件版后台对 /api/* 强制校验访问标识（handshake 换 token）。
// 握手本身不带 token，其余请求都要带；拿到过就复用，401 时重握一次再重试。
async function wpsConnectorVerifyBridge() {
  const response = await fetch(`${wpsConnectorBridgeUrl}/api/health`, { cache: "no-store" });
  const health = await response.json();
  if (!response.ok || health?.name !== "connector-suite-dsh") {
    throw new Error("WPS Connector bridge identity mismatch");
  }
}
let wpsConnectorToken = "";
let wpsConnectorHandshakePromise = null;
async function wpsConnectorHandshake() {
  if (wpsConnectorHandshakePromise) return wpsConnectorHandshakePromise;
  wpsConnectorHandshakePromise = (async () => {
    try {
      await wpsConnectorVerifyBridge();
      const response = await fetch(`${wpsConnectorBridgeUrl}/api/handshake`, {
        headers: { "content-type": "application/json" },
      });
      const json = await response.json();
      if (!response.ok || !json?.token) throw new Error("WPS Connector handshake failed");
      wpsConnectorToken = String(json.token);
      return wpsConnectorToken;
    } catch (error) {
      wpsConnectorToken = "";
      throw error;
    } finally {
      wpsConnectorHandshakePromise = null;
    }
  })();
  return wpsConnectorHandshakePromise;
}
async function wpsConnectorRequest(path, options = {}) {
  // timeoutMs 只给本次调用用，不转发给 fetch。
  const { timeoutMs, ...fetchOptions } = options || {};
  const effectiveTimeoutMs = Number.isFinite(Number(timeoutMs)) && Number(timeoutMs) > 0
    ? Number(timeoutMs)
    : WPS_CONNECTOR_BRIDGE_REQUEST_TIMEOUT_MS;
  const controller = typeof AbortController === "function" ? new AbortController() : null;
  const timeout = setTimeout(() => controller?.abort(), effectiveTimeoutMs);
  let response;
  const send = async (token) => {
    await wpsConnectorVerifyBridge();
    const headers = { "content-type": "application/json", ...(fetchOptions.headers || {}) };
    if (token) headers["x-connector-token"] = token;
    return fetch(`${wpsConnectorBridgeUrl}${path}`, {
      ...fetchOptions,
      ...(controller ? { signal: controller.signal } : {}),
      headers,
    });
  };
  try {
    if (!wpsConnectorToken && !path.startsWith("/api/handshake")) await wpsConnectorHandshake();
    response = await send(wpsConnectorToken);
    // 插件重启会换 token，旧 token 立刻失效。重握一次再试，避免整个注册链路卡死。
    if (response.status === 401 && !path.startsWith("/api/handshake")) {
      wpsConnectorToken = "";
      await wpsConnectorHandshake();
      response = await send(wpsConnectorToken);
    }
  } catch (error) {
    if (controller?.signal?.aborted) {
      const timeoutError = new Error(`Bridge request timed out after ${effectiveTimeoutMs}ms: ${path}`);
      timeoutError.code = "BRIDGE_REQUEST_TIMEOUT";
      throw timeoutError;
    }
    throw error;
  } finally {
    clearTimeout(timeout);
  }
  const json = await response.json();
  if (!json.ok) {
    const error = new Error(json.error?.message || `Bridge request failed: ${path}`);
    error.code = json.error?.code || "BRIDGE_REQUEST_FAILED";
    error.details = json.error?.details || {};
    error.httpStatus = response.status;
    throw error;
  }
  return json;
}
// P2-4：冻结窗格。冻结是窗口级属性，只作用于当前活动表：显式传了 sheetName 且
// 不等于活动表名时直接报错，绝不静默切表。应用顺序为先解冻、设 SplitRow/SplitColumn、
// 再打开 FreezePanes，最后回读核验。
function wpsConnectorEtFreezePanesVerified(input={}){
  const plan=globalThis.ConnectorIncremental.verifiedFreezePlan(input),app=wpsConnectorApp(),window=wpsConnectorMember(app,"ActiveWindow");
  const name=()=>wpsConnectorMember(wpsConnectorMember(app,"ActiveSheet"),"Name");
  const fail=(code,message,possiblyApplied=false)=>wpsConnectorFail(code,message,{sheetName:plan.sheetName,possiblyApplied});
  if(!window||name()!==plan.sheetName)fail("FREEZE_ACTIVE_SHEET_REQUIRED","Native freeze applies only to exact active worksheet; no activation/no change.");
  const state=()=>{const f=wpsConnectorMember(window,"FreezePanes"),rows=wpsConnectorMember(window,"SplitRow"),columns=wpsConnectorMember(window,"SplitColumn");if(![true,false,-1,0,1].includes(f)||!Number.isInteger(rows)||!Number.isInteger(columns)||rows<0||columns<0)fail("FREEZE_UNAVAILABLE","Native freeze and split dimensions unavailable.");return {frozen:[true,-1,1].includes(f),rows,columns};};
  const before=state(),expected={frozen:plan.rows!==0||plan.columns!==0,rows:plan.rows,columns:plan.columns},changed=JSON.stringify(before)!==JSON.stringify(expected);
  try{if(changed){window.FreezePanes=false;window.SplitRow=plan.rows;window.SplitColumn=plan.columns;if(expected.frozen)window.FreezePanes=true;}
    const after=state();if(name()!==plan.sheetName||JSON.stringify(after)!==JSON.stringify(expected))throw Error("Native frozen pane readback differs.");
    return {host:"et",sheetName:plan.sheetName,before,after,changed,verification:{ok:true,status:"passed",scope:"activeWorksheetView"}};
  }catch(e){fail("FREEZE_WRITE_UNVERIFIED","Native view state unverified; inspect before retry.",changed);}
}
function wpsConnectorEtSetTabColorVerified(input={}){
  const plan=globalThis.ConnectorIncremental.verifiedTabColorPlan(input),sheets=wpsConnectorWorksheets();
  const fail=(code,message,possiblyApplied=false)=>wpsConnectorFail(code,message,{sheetName:plan.sheetName,possiblyApplied});
  const inventory=()=>{const n=wpsConnectorMember(sheets,"Count");if(!Number.isInteger(n)||n<1||n>200)throw Error("Worksheet inventory unavailable.");const items=[];for(let i=1;i<=n;i++){const sheet=sheets.Item(i),name=wpsConnectorMember(sheet,"Name"),tab=wpsConnectorMember(sheet,"Tab"),idx=wpsConnectorMember(tab,"ColorIndex"),color=wpsConnectorMember(tab,"Color");if(typeof name!=="string"||!name||!tab||!Number.isInteger(idx)||idx!==-4142&&(!Number.isInteger(color)||color<0||color>0xffffff))throw Error("Native tab color state unavailable.");items.push({name,tab,color:idx===-4142?null:wpsConnectorEtTabColorHex(color)});}return items;};
  let before;try{before=inventory();}catch{fail("TAB_COLOR_UNAVAILABLE","Exact native worksheet tab color inventory unavailable.");}
  const target=before.find(x=>x.name===plan.sheetName);if(!target)fail("TAB_COLOR_UNAVAILABLE","Exact named worksheet missing.");
  const changed=target.color!==plan.color;
  try{if(changed){if(plan.color===null)target.tab.ColorIndex=-4142;else target.tab.Color=wpsConnectorColorValue(plan.color);}
    const after=inventory();if(after.length!==before.length||after.some((x,i)=>x.name!==before[i].name||x.color!==(x.name===plan.sheetName?plan.color:before[i].color)))throw Error("Tab inventory mismatch.");
    return {host:"et",sheetName:plan.sheetName,color:plan.color,previousColor:target.color,changed,verification:{ok:true,status:"passed",otherTabsVerified:true}};
  }catch(e){fail("TAB_COLOR_UNVERIFIED","Native color readback differs; inspect before retry.",changed);}
}
function wpsConnectorEtFreezePanes(input = {}) {
  const app = wpsConnectorApp();
  let window = null;
  try { window = wpsConnectorMember(app, "ActiveWindow"); } catch {}
  if (!window) wpsConnectorFail("HOST_UNSUPPORTED", "宿主没有 Application.ActiveWindow，无法操作冻结窗格。", { host: "et" });
  const activeSheet = wpsConnectorMember(app, "ActiveSheet");
  const activeSheetName = String(wpsConnectorMember(activeSheet, "Name") || "");
  const requested = input.sheetName;
  if (requested !== undefined && requested !== null && String(requested) !== activeSheetName) {
    wpsConnectorFail("ET_FREEZE_REQUIRES_ACTIVE_SHEET", "冻结窗格只作用于当前活动表，不能跨表操作。请先激活目标表，或去掉 sheetName 参数。", { requestedSheetName: String(requested), activeSheetName });
  }
  if (input.clear === true) {
    window.FreezePanes = false;
    window.SplitRow = 0;
    window.SplitColumn = 0;
    let frozen = false;
    try { frozen = wpsConnectorFormatBoolean(wpsConnectorMember(window, "FreezePanes")); } catch {}
    return { host: "et", sheetName: activeSheetName, frozen: false, cleared: true, rows: 0, columns: 0 };
  }
  const rows = input.rows === undefined ? 1 : wpsConnectorInteger(input.rows, "rows", 0);
  const columns = input.columns === undefined ? 0 : wpsConnectorInteger(input.columns, "columns", 0);
  if (rows === 0 && columns === 0) {
    wpsConnectorFail("INVALID_ARGUMENT", "rows 与 columns 不能同时为 0；如要取消冻结请传 clear: true。", { rows, columns });
  }
  window.FreezePanes = false;
  window.SplitRow = rows;
  window.SplitColumn = columns;
  window.FreezePanes = true;
  const result = { host: "et", sheetName: activeSheetName, rows, columns };
  try {
    result.frozen = wpsConnectorFormatBoolean(wpsConnectorMember(window, "FreezePanes"));
    result.verified = true;
  } catch (error) {
    result.frozen = false;
    result.verified = false;
    result.reason = error?.message || String(error);
  }
  return result;
}
// P2-4：工作表标签颜色。tab 颜色是 sheet 级属性，sheetName 必填（上游 P0-1 gate 也覆盖）。
// 清除优先 ColorIndex = -4142（xlColorIndexNone），宿主不支持时回退 Tab.Color = false。
function wpsConnectorEtTabColorHex(color) {
  const numeric = Number(color);
  if (!Number.isFinite(numeric)) return null;
  // WPS/Excel 的 Tab.Color 是 BGR 序；宿主读回来的值按低字节=红、中字节=绿、高字节=蓝还原。
  const red = numeric & 0xff;
  const green = (numeric >> 8) & 0xff;
  const blue = (numeric >> 16) & 0xff;
  const hex = (value) => value.toString(16).padStart(2, "0");
  return `#${hex(red)}${hex(green)}${hex(blue)}`.toUpperCase();
}
function wpsConnectorEtSetTabColor(input = {}) {
  const sheetName = String(input.sheetName ?? "").trim();
  if (!sheetName) wpsConnectorFail("INVALID_ARGUMENT", "sheetName 必填：设置标签颜色必须显式指定工作表。", { field: "sheetName" });
  const sheet = wpsConnectorSheet({ sheetName });
  const tab = wpsConnectorMember(sheet, "Tab");
  if (!tab) wpsConnectorFail("HOST_UNSUPPORTED", "宿主工作表没有 Tab 对象，无法设置标签颜色。", { sheetName });
  const clear = input.clear === true;
  const color = typeof input.color === "string" ? input.color.trim() : input.color;
  const wantsClear = clear || color === undefined || color === null || color === "" || String(color).toLowerCase() === "none";
  if (wantsClear) {
    let cleared = false;
    try { tab.ColorIndex = -4142; cleared = true; } catch {}
    if (!cleared) {
      try { tab.Color = false; cleared = true; } catch {}
    }
    if (!cleared) wpsConnectorFail("HOST_UNSUPPORTED", "宿主不支持清除标签颜色。", { sheetName });
    const result = { host: "et", sheetName, tabColor: null, cleared: true };
    try {
      const readback = Number(wpsConnectorMember(tab, "ColorIndex"));
      result.verified = readback === -4142;
      if (!result.verified) result.reason = `ColorIndex 回读为 ${readback}，期望 -4142。`;
    } catch (error) {
      result.verified = false;
      result.reason = error?.message || String(error);
    }
    return result;
  }
  const colorText = String(color);
  if (!/^#[0-9a-fA-F]{6}$/.test(colorText)) {
    wpsConnectorFail("INVALID_ARGUMENT", "color 必须是 #RRGGBB 格式，或传 clear: true / \"none\" 清除标签颜色。", { field: "color", value: colorText });
  }
  tab.Color = wpsConnectorColorValue(colorText);
  const result = { host: "et", sheetName, cleared: false };
  try {
    const readback = Number(wpsConnectorMember(tab, "Color"));
    const hex = wpsConnectorEtTabColorHex(readback);
    result.tabColor = hex;
    result.verified = hex === colorText.toUpperCase();
    if (!result.verified) result.reason = `标签颜色回读为 ${hex ?? String(readback)}，期望 ${colorText.toUpperCase()}。`;
  } catch (error) {
    result.tabColor = null;
    result.verified = false;
    result.reason = error?.message || String(error);
  }
  return result;
}
function wpsConnectorScope() {
  const app = wpsConnectorApp();
  const host = wpsConnectorDetectHost(app);
  const documentIdentity = wpsConnectorDocumentIdentity(app, host);
  // A host window alone is not a document. An unnamed real COM object has a
  // runtimeKey and remains eligible even if both Name and FullName are empty.
  const documentKey = documentIdentity.runtimeKey ? wpsConnectorDocumentKey(host, documentIdentity) : "";
  const sessionId = documentKey ? `wps-${host}-${wpsConnectorHash(documentKey)}` : "";
  // Actual registered native handler map is the capability source; no
  // third list to drift when the unified registry adds a tool.
  const capabilities = ["et","wpp"].includes(host)
    ? Object.keys(WPS_CONNECTOR_TOOL_HANDLERS).filter(name=>name.startsWith(host+".")||(host==="wpp"&&name==="wps.open_pane"))
    : [];
  return { app, host, documentIdentity, documentKey, sessionId, capabilities };
}
async function wpsConnectorRegister(options = {}) {
  const background = options.background === true;
  const { app, host, documentIdentity, documentKey, sessionId, capabilities } = wpsConnectorScope();
  if (host === "et" || host === "wpp") wpsConnectorKnownHost = host;
  if (!sessionId || (wpsConnectorOpenSessionIds !== null && !wpsConnectorOpenSessionIds.includes(sessionId))) return null;
  wpsConnectorSessionId = sessionId;
  wpsConnectorCurrentDocumentKey = documentKey;
  const activeContext = background ? null : wpsConnectorActiveContext(app, host);
  const json = await wpsConnectorRequest("/api/sessions/register", {
    method: "POST",
    body: JSON.stringify({
      sessionId,
      host,
      documentName: documentIdentity.name,
      documentIdentity,
      documentKey,
      activeContext,
      capabilities,
      commandProtocol: "execution-id-v1",
      clientId: WPS_CONNECTOR_CLIENT_ID,
      clientVersion: WPS_CONNECTOR_CLIENT_VERSION,
      clientBuild: WPS_CONNECTOR_CLIENT_BUILD,
    }),
  });
  wpsConnectorSessionInfo = {
    status: "已注册",
    sessionId: json.session?.sessionId || sessionId,
    host: json.session?.host || host,
    documentName: json.session?.documentName || documentIdentity.name,
    documentKey: json.session?.documentKey || documentKey,
    clientVersion: json.session?.clientVersion || WPS_CONNECTOR_CLIENT_VERSION,
    clientBuild: json.session?.clientBuild || WPS_CONNECTOR_CLIENT_BUILD,
  };
  if (typeof window !== "undefined") window.wpsConnectorSessionInfo = wpsConnectorSessionInfo;
  wpsConnectorLastIdentityRefreshAt = Date.now();
  return json.session;
}
async function wpsConnectorEnsureSession() {
  const { documentKey, sessionId } = wpsConnectorScope();
  if (wpsConnectorSessionId !== sessionId || wpsConnectorCurrentDocumentKey !== documentKey) {
    return wpsConnectorRegister();
  }
  return wpsConnectorSessionInfo;
}

/**
 * 本进程现在开着哪些文档。
 *
 * 面板要列的是"你开着哪些文件"，不是"你正在看哪个文件"。所以这里枚举宿主里
 * 全部打开的文档（表格是 Workbooks，文字是 Documents），每个都算出会话号，
 * 一起报给服务端；文档关掉以后自然就不在清单里，服务端据此把旧会话清掉。
 */
function wpsConnectorOpenDocuments(host) {
  const documents = [];
  try {
    const app = wpsConnectorApp();
    if (host === "et") {
      const workbooks = app?.Workbooks;
      if (!workbooks) throw new Error("WPS Workbooks collection unavailable");
      const rawCount = wpsConnectorMember(workbooks, "Count");
      const count = Number(rawCount);
      if (rawCount === "" || rawCount == null || !Number.isInteger(count) || count < 0) throw new Error("Invalid WPS Workbooks count");
      for (let index = 1; index <= count; index += 1) {
        let workbook;
        workbook = wpsConnectorMember(workbooks, "Item", index);
        if (!workbook) throw new Error(`WPS workbook ${index} unavailable`);
        let sheet = null;
        try { sheet = workbook.ActiveSheet || wpsConnectorMember(workbook.Worksheets, "Item", 1); } catch {}
        const identity = wpsConnectorEtWorkbookIdentity(workbook, sheet);
        const documentKey = wpsConnectorDocumentKey("et", identity);
        documents.push({
          sessionId: `wps-et-${wpsConnectorHash(documentKey)}`,
          documentName: identity.name,
          documentKey,
          documentIdentity: identity,
        });
      }
    } else if (host === "wpp") {
      const collection = app?.Documents;
      if (!collection) throw new Error("WPS Documents collection unavailable");
      const rawCount = wpsConnectorMember(collection, "Count");
      const count = Number(rawCount);
      if (rawCount === "" || rawCount == null || !Number.isInteger(count) || count < 0) throw new Error("Invalid WPS Documents count");
      for (let index = 1; index <= count; index += 1) {
        let document;
        document = wpsConnectorMember(collection, "Item", index);
        if (!document) throw new Error(`WPS document ${index} unavailable`);
        const identity = wpsConnectorWppDocumentIdentityOf(document);
        const documentKey = wpsConnectorDocumentKey("wpp", identity);
        documents.push({
          sessionId: `wps-wpp-${wpsConnectorHash(documentKey)}`,
          documentName: identity.name,
          documentKey,
          documentIdentity: identity,
        });
      }
    }
  } catch (error) {
    console.error(error);
    return null; // Partial or failed enumeration must never delete live sessions.
  }
  return documents;
}

/** 把"还开着哪些文档"报给服务端，换回每个文档对上的会话号。 */
async function wpsConnectorReconcile() {
  const host = wpsConnectorSessionInfo?.host || (wpsConnectorSessionId.match(/^wps-([^-]+)/)?.[1] || "") || wpsConnectorKnownHost;
  if (host !== "et" && host !== "wpp") return null;
  const documents = wpsConnectorOpenDocuments(host);
  if (documents === null) {
    wpsConnectorEnumerationFailed = true;
    return null;
  }
  wpsConnectorEnumerationFailed = false;
  // Only IDs observed in this runtime can be polled. Apply the snapshot before
  // awaiting the bridge so a concurrent heartbeat cannot revive a closed tab.
  wpsConnectorOpenSessionIds = documents.map((document) => document.sessionId);
  if (!wpsConnectorOpenSessionIds.includes(wpsConnectorSessionId)) {
    wpsConnectorSessionId = "";
    wpsConnectorCurrentDocumentKey = "";
    wpsConnectorSessionInfo = null;
    if (typeof window !== "undefined") window.wpsConnectorSessionInfo = null;
  }
  let json;
  try {
    json = await wpsConnectorRequest("/api/sessions/reconcile", {
      method: "POST",
      body: JSON.stringify({
        clientId: WPS_CONNECTOR_CLIENT_ID,
        host,
        documents,
        commandProtocol: "execution-id-v1",
        clientVersion: WPS_CONNECTOR_CLIENT_VERSION,
        clientBuild: WPS_CONNECTOR_CLIENT_BUILD,
      }),
    });
  } catch (error) {
    // 老服务端没有这条接口。不影响读写，只是文档列表会继续按旧逻辑走。
    if (error?.code !== "ROUTE_NOT_FOUND" && error?.httpStatus !== 404) throw error;
    return null;
  }
  // A new server explicitly acknowledges which sessions were refreshed by
  // reconcile. Skip redundant per-document heartbeats while that ack is fresh.
  // A legacy server, rejected session or failed reconcile keeps normal heartbeats.
  if (json?.reconcileHeartbeat === true) {
    const at = Date.now();
    wpsConnectorReconciledHeartbeatAt = new Map((json.sessions || []).filter(session => wpsConnectorOpenSessionIds.includes(session.sessionId)).map(session => [session.sessionId, at]));
  } else wpsConnectorReconciledHeartbeatAt.clear();
  if (wpsConnectorStarted && wpsConnectorOpenSessionIds.some(id => !wpsConnectorPollInFlightSessions.has(id))) wpsConnectorSchedulePoll(WPS_CONNECTOR_POLL_WAKE_DELAY_MS, { explicit: true });
  // 用户切了标签页以后，"当前活跃文档"会变。活跃文档决定命令发到哪个会话，
  // 所以这里按服务端返回的清单重新认一次活跃文档的会话号。
  const active = wpsConnectorScope();
  const matched = (json.sessions || []).find((session) => session.documentKey === active.documentKey);
  if (matched) {
    wpsConnectorSessionId = matched.sessionId;
    wpsConnectorCurrentDocumentKey = active.documentKey;
    wpsConnectorSessionInfo = {
      ...(wpsConnectorSessionInfo || {}),
      status: "已注册",
      sessionId: matched.sessionId,
      host: matched.host || active.host,
      documentName: matched.documentName || active.documentIdentity.name,
      documentKey: matched.documentKey || active.documentKey,
      clientVersion: WPS_CONNECTOR_CLIENT_VERSION,
      clientBuild: WPS_CONNECTOR_CLIENT_BUILD,
    };
    if (typeof window !== "undefined") {
      window.wpsConnectorSessionInfo = wpsConnectorSessionInfo;
      window.dispatchEvent?.(new CustomEvent("wpsConnectorStateChanged"));
    }
  }
  return json;
}
function wpsConnectorTargetPath(target = {}) {
  const identity = target.documentIdentity || {};
  const values = [identity.fullPath, identity.url, target.documentKey, target.documentPath].filter(Boolean).map((value) => String(value));
  return values.flatMap((value) => [value, value.replace(/^(et|wpp)::/, "")]);
}
function wpsConnectorFindEtWorkbook(app, target = {}) {
  const workbooks = app?.Workbooks;
  const count = Number(wpsConnectorMember(workbooks, "Count") || 0);
  const targetPaths = new Set(wpsConnectorTargetPath(target));
  const targetName = String(target.documentName || target.documentIdentity?.name || "").trim();
  let nameMatch = null;
  for (let index = 1; index <= count; index += 1) {
    let workbook;
    try { workbook = wpsConnectorMember(workbooks, "Item", index) || workbooks.Item(index); } catch { continue; }
    if (!workbook) continue;
    const fullPath = String(wpsConnectorCall(workbook.FullName) || "");
    const name = String(wpsConnectorCall(workbook.Name) || "");
    if (targetPaths.has(fullPath) || targetPaths.has(name)) return workbook;
    if (!nameMatch && targetName && name === targetName) nameMatch = workbook;
  }
  return nameMatch;
}
function wpsConnectorFindWppDocument(app, target = {}) {
  const documents = app?.Documents;
  const count = Number(wpsConnectorMember(documents, "Count") || 0);
  const targetPaths = new Set(wpsConnectorTargetPath(target));
  const targetName = String(target.documentName || target.documentIdentity?.name || "").trim();
  const targetHasStableIdentity = Boolean(targetName || target.documentIdentity?.fullPath || target.documentIdentity?.runtimeKey);
  if (!targetHasStableIdentity) {
    try {
      const active = app?.ActiveDocument;
      if (active) return active;
      if (count === 1) return wpsConnectorMember(documents, "Item", 1) || documents?.Item?.(1) || null;
    } catch {}
  }
  let nameMatch = null;
  for (let index = 1; index <= count; index += 1) {
    let document;
    try { document = wpsConnectorMember(documents, "Item", index) || documents.Item(index); } catch { continue; }
    if (!document) continue;
    const fullPath = String(wpsConnectorCall(document.FullName) || "");
    const name = String(wpsConnectorCall(document.Name) || "");
    if (targetPaths.has(fullPath) || targetPaths.has(name)) return document;
    if (!nameMatch && targetName && name === targetName) nameMatch = document;
  }
  return nameMatch;
}
function wpsConnectorFindTargetDocument(app, target = {}) {
  if (String(target.host || "").startsWith("et")) return wpsConnectorFindEtWorkbook(app, target);
  if (String(target.host || "").startsWith("wpp")) return wpsConnectorFindWppDocument(app, target);
  return null;
}
function wpsConnectorDocumentIsActive(app, document, target = {}) {
  if (!document) return false;
  let active = null;
  try { active = app?.ActiveDocument; } catch {}
  if (active === document) return true;
  // 表格宿主没有 ActiveDocument：ActiveWorkbook 才是"当前活动文档"。
  // 不比这一项的话，表格命令永远走不到激活分支，也就永远不会切换文档。
  try { if (active == null && app?.ActiveWorkbook === document) return true; } catch {}
  const targetName = String(target.documentName || target.documentIdentity?.name || "").trim();
  if (!targetName) return false;
  try {
    const activeName = String(wpsConnectorCall(active?.Name) || "").trim();
    const documentName = String(wpsConnectorCall(document.Name) || "").trim();
    return activeName === targetName && documentName === targetName;
  } catch {
    return false;
  }
}
/**
 * 命令执行前的目标文档校验与切换。
 *
 * 加载项按宿主进程跑，一个表格进程里可以同时开着好几个工作簿，而读写代码取的是
 * "当前活动工作簿"。服务端按绑定校验放行的命令，如果被同一进程里另一个窗格捡走，
 * 就会写到别的（可能未绑定的）文档上。所以执行前必须拿命令自带的目标身份
 * （服务端在 enqueueCommand 里写入，调用方无法覆盖）核对本进程：
 *
 *   1. 目标文档没开 → SESSION_DOCUMENT_NOT_FOUND
 *   2. 目标文档开着但不是当前活动文档 → 先激活，激活失败 → SESSION_DOCUMENT_ACTIVATE_FAILED
 *   3. 激活后活动文档仍不是目标文档 → SESSION_DOCUMENT_MISMATCH（拒绝执行）
 *
 * 命令里没有目标身份（老服务端）时只做切换、不做拒绝：老服务端发出的命令本来就
 * 没有目标可核对，拒掉会让升级中间态整体不可用。安全保证由新服务端 + 本校验共同完成。
 */
function wpsConnectorActivateCommandTarget(command) {
  if (!command?.toolName?.startsWith("et.") && !command?.toolName?.startsWith("wpp.")) return;
  const target = command.input?.__wpsConnectorTarget;
  if (!target) return;
  const app = wpsConnectorApp();
  const targetDocument = wpsConnectorFindTargetDocument(app, target);
  if (!targetDocument) {
    wpsConnectorFail("SESSION_DOCUMENT_NOT_FOUND", `Target WPS document is not open: ${target.documentName || target.documentKey || target.sessionId}`, {
      sessionId: target.sessionId,
      documentName: target.documentName,
      documentKey: target.documentKey,
    });
  }
  try {
    // The pane is already hosted by the active Writer document in the normal
    // path. Calling Activate() from a WPS Writer pane can re-enter the host UI
    // and block Ribbon/document painting, so only activate a genuinely other
    // document.
    if (!wpsConnectorDocumentIsActive(app, targetDocument, target) && typeof targetDocument.Activate === "function") targetDocument.Activate();
    if (String(target.host || "").startsWith("et")) {
      const sheetName = String(target.documentIdentity?.sheetName || "").trim();
      if (sheetName) {
        const sheets = targetDocument.Worksheets;
        const sheet = wpsConnectorMember(sheets, "Item", sheetName) || sheets?.Item?.(sheetName);
        if (sheet && typeof sheet.Activate === "function") sheet.Activate();
      }
    }
  } catch (error) {
    if (error?.code) throw error;
    wpsConnectorFail("SESSION_DOCUMENT_ACTIVATE_FAILED", `Failed to activate target WPS document: ${target.documentName || target.documentKey || target.sessionId}`, {
      sessionId: target.sessionId,
      documentName: target.documentName,
      documentKey: target.documentKey,
      hostMessage: error.message,
    });
  }
  // 切换后必须复核：Activate() 可能在 WPS 里静默失败（文档只读、宿主不支持、窗口被占用）。
  // 复核不过就拒绝执行——宁可报错，也不能把命令落到另一个文档上。
  const targetHost = String(target.host || "").startsWith("wpp") ? "wpp" : "et";
  const active = wpsConnectorScope();
  if (active.host !== targetHost || active.documentKey !== String(target.documentKey || "")) {
    wpsConnectorFail("SESSION_DOCUMENT_MISMATCH", "命令目标文档与当前活动文档不一致，已拒绝执行。", {
      sessionId: target.sessionId,
      toolName: command.toolName,
      targetHost,
      targetDocumentName: target.documentName || "",
      targetDocumentKey: String(target.documentKey || ""),
      activeHost: active.host,
      activeDocumentName: active.documentIdentity?.name || "",
      activeDocumentKey: active.documentKey,
    });
  }
  // 命令已在本进程的目标文档上执行，同步会话号：后续心跳/注册按这个文档走。
  wpsConnectorSessionId = active.sessionId;
  wpsConnectorCurrentDocumentKey = active.documentKey;
}
async function wpsConnectorListHostSessions(host) {
  const json = await wpsConnectorRequest(`/api/sessions?onlyOnline=true&host=${encodeURIComponent(host)}`);
  return Array.isArray(json.sessions) ? json.sessions : [];
}
function wpsConnectorNormalizeValues(values) {
  if (!Array.isArray(values)) return [[values]];
  if (!Array.isArray(values[0])) return [values];
  return values;
}
function wpsConnectorRequireMatrix(value, field) {
  if (value === undefined || value === null) return null;
  if (!Array.isArray(value) || !value.length || !value.every((row) => Array.isArray(row) && row.length > 0)) {
    wpsConnectorFail("INVALID_ARGUMENT", String(field) + " must be a non-empty two-dimensional array with non-empty rows.", { field, expected: "array[]", valueType: Array.isArray(value) ? "array" : typeof value });
  }
  return value;
}
function wpsConnectorEtSelection() {
  const app = wpsConnectorApp();
  const selection = app.Selection;
  const shape = wpsConnectorEtSelectionShape(selection);
  if (shape.cellCount > WPS_CONNECTOR_SELECTION_PREVIEW_CELL_LIMIT) {
    return {
      host: "et",
      sheetName: String(wpsConnectorCall(app.ActiveSheet?.Name) || ""),
      ...wpsConnectorLargeSelectionContext(shape),
      values: null,
      text: "",
    };
  }
  const values = wpsConnectorMember(selection, "Value2");
  return {
    host: "et",
    sheetName: String(wpsConnectorCall(app.ActiveSheet?.Name) || ""),
    ...shape,
    previewSkipped: false,
    values,
    text: String(wpsConnectorMember(selection, "Text") || ""),
  };
}
function wpsConnectorEtSelectRange(input = {}) {
  const strict=input.verifySelection===true;
  if(strict&&(typeof input.sheetName!=="string"||!input.sheetName.trim()))wpsConnectorFail("NAVIGATION_TARGET_REQUIRED","Explicit sheetName required.");
  const { sheet, range, address } = wpsConnectorRange(input);
  const normalize=v=>String(v||"").split("!").at(-1).replace(/\$/g,"").toUpperCase().replace(/^([A-Z]+[0-9]+):\1$/,"$1");
  const guard=()=>{if(input.__wpsConnectorTarget?.documentKey){const scope=wpsConnectorScope();return scope.host==="et"&&scope.documentKey===input.__wpsConnectorTarget.documentKey;}return true;};
  if(strict&&(!guard()||wpsConnectorMember(sheet,"Name")!==input.sheetName))wpsConnectorFail("NAVIGATION_TARGET_MISMATCH","Exact document/worksheet identity not proven.");
  try { if (typeof sheet.Activate === "function") sheet.Activate(); } catch {}
  try {
    if (typeof range.Select === "function") range.Select();
    else if (typeof wpsConnectorApp().Goto === "function") wpsConnectorApp().Goto(range);
    else wpsConnectorFail("HOST_UNSUPPORTED", "WPS Spreadsheet range Select API is not available.");
  } catch (error) {
    if (error?.code) throw error;
    wpsConnectorFail("ET_SELECT_RANGE_FAILED", "WPS Spreadsheet failed to select the requested range.", { hostMessage: error.message, sheetName: input.sheetName || "", address });
  }
  if(strict){
    const app=wpsConnectorApp(),active=String(wpsConnectorMember(app.ActiveSheet,"Name")||""),selected=wpsConnectorEtAddress(app.Selection);
    if(!guard()||active!==input.sheetName||normalize(selected)!==normalize(address))wpsConnectorFail("NAVIGATION_UNVERIFIED","Active worksheet or native selection did not match; no content changed.",{activeSheet:active,selectedAddress:selected});
    return {host:"et",selected:true,sheetName:active,address:selected,verification:{ok:true,status:"passed",activeSheet:active,selectedAddress:selected}};
  }
  return { host: "et", selected: true, sheetName: String(wpsConnectorMember(sheet, "Name") || input.sheetName || ""), address };
}

function wpsConnectorEtSaveWorkbook(input = {}) {
  const app = wpsConnectorApp();
  const workbook = app.ActiveWorkbook;
  if (!workbook) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Spreadsheet active workbook is not available.");
  const identity = wpsConnectorDocumentIdentity(app, "et");
  try {
    if (typeof workbook.Save === "function") workbook.Save();
    else wpsConnectorFail("HOST_UNSUPPORTED", "WPS Spreadsheet workbook Save API is not available.");
  } catch (error) {
    if (error?.code) throw error;
    wpsConnectorFail("SAVE_FAILED", "WPS Spreadsheet failed to save the active workbook.", { hostMessage: error.message, documentIdentity: identity });
  }
  let readback = null;
  if (input.readback === true || input.checksum === true) {
    try {
      const sheets = wpsConnectorEtListWorksheets();
      readback = { worksheetCount: sheets.count, worksheetNames: sheets.worksheets.map((sheet) => sheet.name), checksum: wpsConnectorHash(JSON.stringify(sheets.worksheets.map((sheet) => sheet.name))) };
    } catch (error) {
      readback = { warning: error.message };
    }
  }
  return { host: "et", saved: true, path: identity.fullPath || identity.path || identity.name || "", savedAt: new Date().toISOString(), documentIdentity: identity, readback };
}

function wpsConnectorEtRange(input = {}, address, field = "address") {
  const text = String(address || "").trim();
  if (!text) wpsConnectorFail("INVALID_ADDRESS", `${field} is required.`, { field });
  const match = /^(?:(?:'([^']+)'|([^!]+))!)?\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?$/.exec(text);
  if (!match) wpsConnectorFail("INVALID_ADDRESS", `Invalid range address: ${text}`, { field, address: text });
  const sourceSheetName = match[1] || match[2] || "";
  const local = `${match[3]}${match[4]}${match[5] ? `:${match[5]}${match[6]}` : ""}`;
  const targetSheet = sourceSheetName ? wpsConnectorSheet({ ...input, sheetName: sourceSheetName }) : wpsConnectorSheet(input);
  try {
    const range = targetSheet.Range(local);
    if (!range) throw new Error("empty range");
    return {
      sheet: targetSheet,
      range,
      address: text,
      sheetName: String(wpsConnectorMember(targetSheet, "Name") || sourceSheetName || input.sheetName || ""),
    };
  } catch (error) {
    if (error?.code) throw error;
    wpsConnectorFail("INVALID_ADDRESS", `Invalid range address: ${text}`, { field, address: text, hostMessage: error?.message || String(error) });
  }
}
function wpsConnectorEtAnchor(input = {}) {
  const { sheet, address } = wpsConnectorRange(input, "address");
  let left = 0;
  let top = 0;
  try { left = Number(wpsConnectorMember(sheet.Range(address), "Left") || 0); } catch {}
  try { top = Number(wpsConnectorMember(sheet.Range(address), "Top") || 0); } catch {}
  return { sheet, address, left: Number.isFinite(left) ? left : 0, top: Number.isFinite(top) ? top : 0 };
}
function wpsConnectorEtChartTypeConstant(chartType) {
  const type = String(chartType || "").trim().toLowerCase();
  const constant = WPS_CONNECTOR_ET_CHART_TYPE_CONSTANTS[type];
  if (constant === undefined) wpsConnectorFail("INVALID_ARGUMENT", `Unsupported chartType: ${chartType}`, { chartType, supported: Object.keys(WPS_CONNECTOR_ET_CHART_TYPE_CONSTANTS) });
  return constant;
}
function wpsConnectorEtLegendPositionConstant(legendPosition) {
  const position = String(legendPosition || "none").trim().toLowerCase();
  if (position === "none") return null;
  const constant = WPS_CONNECTOR_ET_LEGEND_POSITION_CONSTANTS[position];
  if (constant === undefined) wpsConnectorFail("INVALID_ARGUMENT", `Unsupported legendPosition: ${legendPosition}`, { legendPosition, supported: Object.keys(WPS_CONNECTOR_ET_LEGEND_POSITION_CONSTANTS) });
  return constant;
}
function wpsConnectorEtShapeTypeInfo(shapeType) {
  const type = String(shapeType || "").trim().toLowerCase();
  if (type === "textbox") return { type, textBox: true, autoShapeType: 17 };
  const autoShapeType = WPS_CONNECTOR_ET_SHAPE_TYPE_CONSTANTS[type];
  if (autoShapeType === undefined) wpsConnectorFail("INVALID_ARGUMENT", `Unsupported shapeType: ${shapeType}`, { shapeType, supported: Object.keys(WPS_CONNECTOR_ET_SHAPE_TYPE_CONSTANTS) });
  return { type, textBox: false, autoShapeType };
}
function wpsConnectorEtChartFromShape(shape) {
  if (!shape) return null;
  try { const direct = wpsConnectorMember(shape, "Chart"); if (direct) return direct; } catch {}
  try {
    const chartObject = wpsConnectorMember(shape, "ChartObject");
    if (chartObject) {
      const nested = wpsConnectorMember(chartObject, "Chart");
      if (nested) return nested;
    }
  } catch {}
  return null;
}
function wpsConnectorEtChartTitle(shape) {
  const chart = wpsConnectorEtChartFromShape(shape);
  if (!chart) return "";
  for (const attempt of [
    () => wpsConnectorMember(wpsConnectorMember(chart, "ChartTitle"), "Text"),
    () => wpsConnectorMember(wpsConnectorMember(wpsConnectorMember(chart, "ChartTitle"), "Characters"), "Text"),
    () => wpsConnectorMember(chart, "Title"),
  ]) {
    try {
      const value = attempt();
      if (value !== undefined && value !== null && String(value)) return String(value);
    } catch {}
  }
  return "";
}
function wpsConnectorEtShapeKind(shape) {
  if (wpsConnectorEtChartFromShape(shape)) return "chart";
  const type = Number(wpsConnectorMember(shape, "Type") || 0);
  if ([11, 13].includes(type)) return "picture";
  if (type === 17) return "textBox";
  try { if (wpsConnectorMember(shape, "PictureFormat")) return "picture"; } catch {}
  return "shape";
}
function wpsConnectorEtShapeItem(shape, index, sheetName) {
  const type = Number(wpsConnectorMember(shape, "Type") || 0);
  const item = {
    index,
    name: String(wpsConnectorMember(shape, "Name") || ""),
    kind: wpsConnectorEtShapeKind(shape),
    text: wpsConnectorEtShapeText(shape),
    chartTitle: wpsConnectorEtChartTitle(shape),
    visible: wpsConnectorMember(shape, "Visible"),
    left: wpsConnectorMember(shape, "Left"),
    top: wpsConnectorMember(shape, "Top"),
    width: wpsConnectorMember(shape, "Width"),
    height: wpsConnectorMember(shape, "Height"),
  };
  if (type) item.type = type;
  return item;
}
function wpsConnectorEtLastShape(sheet, beforeCount = 0) {
  const shapes = sheet.Shapes;
  const count = Number(wpsConnectorMember(shapes, "Count") || 0);
  for (let i = count; i > beforeCount; i -= 1) {
    try {
      const shape = shapes.Item(i);
      if (shape) return shape;
    } catch {}
  }
  return null;
}
function wpsConnectorEtAddChartShape(sheet, chartType, left, top, width, height) {
  const shapes = sheet.Shapes;
  const before = Number(wpsConnectorMember(shapes, "Count") || 0);
  const errors = [];
  const attempts = [
    ["Shapes.AddChart2", () => wpsConnectorMember(shapes, "AddChart2", 251, chartType, left, top, width, height, true)],
    ["Shapes.AddChart(type)", () => wpsConnectorMember(shapes, "AddChart", chartType, left, top, width, height)],
    ["Shapes.AddChart(rect)", () => wpsConnectorMember(shapes, "AddChart", left, top, width, height)],
  ];
  for (const [label, attempt] of attempts) {
    try {
      const created = attempt();
      if (created) return created;
      const last = wpsConnectorEtLastShape(sheet, before);
      if (last) return last;
    } catch (error) {
      errors.push({ attempt: label, message: error?.message || String(error) });
    }
  }
  try {
    const chartObjects = wpsConnectorMember(sheet, "ChartObjects");
    if (chartObjects && typeof wpsConnectorMember(chartObjects, "Add") === "function") {
      const chartObject = wpsConnectorMember(chartObjects, "Add", left, top, width, height);
      if (chartObject) return wpsConnectorEtChartFromShape(chartObject) || chartObject;
    }
  } catch (error) {
    errors.push({ attempt: "ChartObjects.Add", message: error?.message || String(error) });
  }
  wpsConnectorFail("CHART_CREATE_FAILED", "WPS Spreadsheet did not create the requested chart.", { chartType, attempts: errors });
}
function wpsConnectorEtChartSeriesCollection(chart) {
  try { return wpsConnectorMember(chart, "SeriesCollection") || null; } catch { return null; }
}
function wpsConnectorEtChartSeriesCount(chart) {
  const collection = wpsConnectorEtChartSeriesCollection(chart);
  if (!collection) return 0;
  try { return Number(wpsConnectorMember(collection, "Count") || 0); } catch { return 0; }
}
function wpsConnectorEtChartSeries(chart, index) {
  const collection = wpsConnectorEtChartSeriesCollection(chart);
  if (!collection) return null;
  try { return collection.Item(index); } catch { return null; }
}
function wpsConnectorEtChartClearSeries(chart) {
  const count = wpsConnectorEtChartSeriesCount(chart);
  for (let i = count; i >= 1; i -= 1) {
    try {
      const series = wpsConnectorEtChartSeries(chart, i);
      if (series && typeof wpsConnectorMember(series, "Delete") === "function") wpsConnectorMember(series, "Delete");
    } catch {}
  }
}
function wpsConnectorEtChartSetSeriesValues(series, range) {
  try { series.Values = range; return true; } catch {}
  try { series.Value = range; return true; } catch {}
  try { wpsConnectorMember(series, "Values", range); return true; } catch {}
  return false;
}
function wpsConnectorEtChartSetSeriesCategories(series, range) {
  try { series.XValues = range; return true; } catch {}
  try { wpsConnectorMember(series, "XValues", range); return true; } catch {}
  return false;
}
function wpsConnectorEtChartAddSeries(chart, resolved) {
  const collection = wpsConnectorEtChartSeriesCollection(chart);
  if (!collection) return null;
  const before = wpsConnectorEtChartSeriesCount(chart);
  for (const attempt of [
    () => wpsConnectorMember(collection, "NewSeries"),
    () => wpsConnectorMember(collection, "Add", resolved.range),
    () => wpsConnectorMember(collection, "Add"),
  ]) {
    try {
      const series = attempt();
      if (series) return series;
      if (wpsConnectorEtChartSeriesCount(chart) > before) return wpsConnectorEtChartSeries(chart, before + 1);
    } catch {}
  }
  return null;
}
function wpsConnectorEtChartApplySource(chart, input, dataRange) {
  const seriesRanges = Array.isArray(input.seriesRanges) ? input.seriesRanges.map((item) => String(item || "").trim()).filter(Boolean) : [];
  if (seriesRanges.length) {
    wpsConnectorEtChartClearSeries(chart);
    const added = [];
    const categoryResolved = input.categoryRange ? wpsConnectorEtRange(input, input.categoryRange, "categoryRange") : null;
    for (const rangeText of seriesRanges) {
      const resolved = wpsConnectorEtRange(input, rangeText, "seriesRanges[]");
      const series = wpsConnectorEtChartAddSeries(chart, resolved);
      if (!series || !wpsConnectorEtChartSetSeriesValues(series, resolved.range)) {
        wpsConnectorFail("CHART_DATA_APPLY_FAILED", "WPS Spreadsheet could not apply one chart series.", { range: rangeText });
      }
      if (categoryResolved) wpsConnectorEtChartSetSeriesCategories(series, categoryResolved.range);
      added.push(rangeText);
    }
    return { sourceApplied: true, seriesApplied: added.length, seriesRanges: added };
  }
  let sourceApplied = false;
  for (const attempt of [
    () => wpsConnectorMember(chart, "SetSourceData", dataRange.range, 2),
    () => wpsConnectorMember(wpsConnectorMember(chart, "Chart"), "SetSourceData", dataRange.range, 2),
  ]) {
    try { attempt(); sourceApplied = true; break; } catch {}
  }
  if (!sourceApplied) {
    const before = wpsConnectorEtChartSeriesCount(chart);
    const series = wpsConnectorEtChartAddSeries(chart, dataRange);
    if (series || wpsConnectorEtChartSeriesCount(chart) > before) {
      if (series) wpsConnectorEtChartSetSeriesValues(series, dataRange.range);
      sourceApplied = true;
    }
  }
  if (!sourceApplied) wpsConnectorFail("CHART_DATA_APPLY_FAILED", "WPS Spreadsheet did not apply the chart data source.", { dataRange: input.dataRange });
  if (input.categoryRange) {
    const categoryResolved = wpsConnectorEtRange(input, input.categoryRange, "categoryRange");
    const count = wpsConnectorEtChartSeriesCount(chart);
    for (let i = 1; i <= count; i += 1) {
      const series = wpsConnectorEtChartSeries(chart, i);
      if (series) wpsConnectorEtChartSetSeriesCategories(series, categoryResolved.range);
    }
  }
  return { sourceApplied: true, seriesApplied: wpsConnectorEtChartSeriesCount(chart), seriesRanges: [] };
}
function wpsConnectorEtChartApplyTitleLegend(chart, input = {}) {
  const title = String(input.title || "").trim();
  if (title) {
    try {
      chart.HasTitle = true;
      const titleObject = wpsConnectorMember(chart, "ChartTitle");
      if (titleObject) {
        try { titleObject.Text = title; } catch { wpsConnectorMember(titleObject, "Text", title); }
      }
    } catch {}
  }
  if (input.legendPosition === undefined) return;
  const legendPosition = wpsConnectorEtLegendPositionConstant(input.legendPosition);
  try {
    chart.HasLegend = legendPosition !== null;
    if (legendPosition !== null) {
      const legend = wpsConnectorMember(chart, "Legend");
      if (legend) legend.Position = legendPosition;
    }
  } catch {}
}
function wpsConnectorEtSetShapeName(shape, name) {
  if (!shape || !name) return String(wpsConnectorMember(shape, "Name") || name || "");
  try { shape.Name = name; } catch { try { wpsConnectorMember(shape, "Name", name); } catch {} }
  return String(wpsConnectorMember(shape, "Name") || name);
}
function wpsConnectorEtVerifyOverlayObject(sheet, expected = {}) {
  const sheetName = String(wpsConnectorMember(sheet, "Name") || "");
  const inspected = wpsConnectorEtSheetOverlays({ sheetName, maxItems: 500 });
  let object = null;
  if (expected.name) object = inspected.shapes.find((item) => item.name === expected.name) || null;
  if (!object && expected.kind) object = inspected.shapes.filter((item) => item.kind === expected.kind).slice(-1)[0] || null;
  return { found: Boolean(object), object: object || null, shapeCount: inspected.counts.shapes };
}
function wpsConnectorEtChartInventory(sheet){
  const shapes=wpsConnectorMember(sheet,"Shapes"),count=wpsConnectorMember(shapes,"Count");
  if(!Number.isInteger(count)||count<0||count>200||!shapes||typeof shapes.Item!=="function")wpsConnectorFail("CHART_INVENTORY_UNAVAILABLE","Native shape inventory unavailable.");
  const items=[];
  for(let i=1;i<=count;i++){
    const shape=shapes.Item(i),name=wpsConnectorMember(shape,"Name"),type=wpsConnectorMember(shape,"Type");
    if(typeof name!=="string"||!name||!Number.isInteger(type)||items.some(x=>x.name===name))wpsConnectorFail("CHART_INVENTORY_UNAVAILABLE","Incomplete shape identity.");
    const chart=wpsConnectorEtChartFromShape(shape);
    if(type===3&&!chart)wpsConnectorFail("CHART_INVENTORY_UNAVAILABLE","Chart object unavailable.");
    if(!chart){items.push({name,type});continue;}
    const collection=wpsConnectorMember(chart,"SeriesCollection"),n=wpsConnectorMember(collection,"Count"),chartType=wpsConnectorMember(chart,"ChartType"),hasTitle=wpsConnectorMember(chart,"HasTitle");
    if(!Number.isInteger(n)||n<0||n>100||!Number.isInteger(chartType)||![true,false,-1,0,1].includes(hasTitle))wpsConnectorFail("CHART_INVENTORY_UNAVAILABLE","Incomplete native chart properties.");
    const formulas=[];
    for(let j=1;j<=n;j++){const f=wpsConnectorMember(collection.Item(j),"Formula");if(typeof f!=="string")wpsConnectorFail("CHART_INVENTORY_UNAVAILABLE","Native linked series formula unavailable.");formulas.push(f);}
    const title=hasTitle?wpsConnectorMember(wpsConnectorMember(chart,"ChartTitle"),"Text"):"";
    if(typeof title!=="string")wpsConnectorFail("CHART_INVENTORY_UNAVAILABLE","Native chart title unavailable.");
    items.push({name,type,chartType,title,formulas});
  }return items;
}
function wpsConnectorEtListChartsVerified(input={}){
  if(typeof input.sheetName!=="string"||!input.sheetName.trim())wpsConnectorFail("CHART_ARGUMENT","Explicit sheetName required.");
  const sheet=wpsConnectorSheet(input);if(wpsConnectorMember(sheet,"Name")!==input.sheetName)wpsConnectorFail("CHART_ARGUMENT","Exact sheet identity required.");
  const inventory=wpsConnectorEtChartInventory(sheet);
  return {host:"et",sheetName:input.sheetName,charts:inventory.filter(x=>Array.isArray(x.formulas)),coverage:"complete",verification:{ok:true,status:"passed"}};
}
function wpsConnectorEtCreateChartVerified(input={}){
  const core=globalThis.ConnectorIncremental;
  const fail=(code,message,possiblyApplied=false)=>wpsConnectorFail(code,message,{sheetName:input.sheetName,name:input.name,possiblyApplied});
  if(!core)fail("CHART_UNAVAILABLE","Verified chart runtime unavailable.");
  const plan=core.verifiedChartPlan(input),sheet=wpsConnectorSheet(plan);
  const guard=()=>!input.__wpsConnectorTarget?.documentKey||wpsConnectorScope().documentKey===input.__wpsConnectorTarget.documentKey;
  if(!guard()||wpsConnectorMember(sheet,"Name")!==plan.sheetName)fail("CHART_ARGUMENT","Exact sheet identity required.");
  const before=wpsConnectorEtChartInventory(sheet);
  if(before.some(x=>x.name.toLowerCase()===plan.name.toLowerCase()))fail("CHART_NAME_EXISTS","Chart/shape name already exists; nothing inserted.");
  const source=sheet.Range(plan.sourceRange),anchor=sheet.Range(plan.anchor),shapes=sheet.Shapes;
  const snapshot=()=>{const v=wpsConnectorMember(source,"Value2"),f=wpsConnectorMember(source,"Formula");if(v===undefined||f===undefined||!Array.isArray(v)||v.length!==plan.rows||v.some(row=>!Array.isArray(row)||row.length!==plan.cols))fail("CHART_SOURCE_UNAVAILABLE","Exact source matrix unavailable.");return {values:v,signature:core.signature(v,f,{})};};
  const initial=snapshot(),names=initial.values[0].slice(1);
  if(names.some(x=>typeof x!=="string"||!x.trim())||initial.values.slice(1).some(row=>row[0]===null||row[0]===undefined||row[0]===""||row.slice(1).some(x=>typeof x!=="number"||!Number.isFinite(x))))fail("CHART_SOURCE_ARGUMENT","Source must have headers, nonempty categories and numeric data.");
  const left=wpsConnectorMember(anchor,"Left"),top=wpsConnectorMember(anchor,"Top"),type=wpsConnectorEtChartTypeConstant(plan.chartType);
  if(!Number.isFinite(left)||!Number.isFinite(top)||typeof shapes.AddChart2!=="function"||!guard())fail("CHART_UNAVAILABLE","Native single chart insertion unavailable; nothing inserted.");
  try{
    // One native insertion call only; never use legacy multi-attempt fallback.
    const shape=shapes.AddChart2(-1,type,left,top,plan.width,plan.height,false);
    const chart=wpsConnectorEtChartFromShape(shape);
    if(!shape||!chart||typeof chart.SetSourceData!=="function")throw Error("Native chart source API unavailable after insertion");
    shape.Name=plan.name;chart.ChartType=type;chart.SetSourceData(source,2);
    const series=wpsConnectorMember(chart,"SeriesCollection"),n=wpsConnectorMember(series,"Count");
    if(n!==plan.series.length)throw Error("Native series count differs from explicit plan");
    for(let i=0;i<n;i++)series.Item(i+1).Formula=plan.series[i].formula;
    chart.HasTitle=true;chart.ChartTitle.Text=plan.title;
    const after=wpsConnectorEtChartInventory(sheet),created=after.find(x=>x.name===plan.name);
    if(!guard()||after.length!==before.length+1||JSON.stringify(after.filter(x=>x.name!==plan.name))!==JSON.stringify(before)||!created||created.chartType!==type||created.title!==plan.title||created.formulas.length!==plan.series.length||!created.formulas.every((f,i)=>core.chartSeriesFormulaMatches(f,plan,i))||snapshot().signature!==initial.signature)throw Error("Native chart/source verification differs");
    return {host:"et",sheetName:plan.sheetName,name:plan.name,chartType:plan.chartType,title:plan.title,sourceRange:plan.sourceRange,linkedSeries:created.formulas,verification:{ok:true,status:"passed",sourceDataPreserved:true,otherChartsAndShapesPreserved:true,linkedSeriesVerified:plan.series.length}};
  }catch(e){fail("CHART_WRITE_UNVERIFIED","Chart may have been inserted, but native verification failed: "+e.message+"; inspect, do not replay.",true);}
}
function wpsConnectorEtCreateChart(input = {}) {
  const anchor = wpsConnectorEtAnchor(input);
  const chartType = String(input.chartType || "").trim().toLowerCase();
  const chartTypeConstant = wpsConnectorEtChartTypeConstant(chartType);
  const dataRange = wpsConnectorEtRange(input, input.dataRange, "dataRange");
  const width = input.width === undefined ? 360 : wpsConnectorPositiveNumber(input.width, "width");
  const height = input.height === undefined ? 240 : wpsConnectorPositiveNumber(input.height, "height");
  const shape = wpsConnectorEtAddChartShape(anchor.sheet, chartTypeConstant, anchor.left, anchor.top, width, height);
  if (!shape) wpsConnectorFail("CHART_CREATE_FAILED", "WPS Spreadsheet did not create the requested chart.", { chartType });
  const chart = wpsConnectorEtChartFromShape(shape);
  if (!chart) wpsConnectorFail("CHART_CREATE_FAILED", "WPS Spreadsheet chart object is not available after insertion.", { chartType });
  wpsConnectorEtChartApplySource(chart, input, dataRange);
  wpsConnectorEtChartApplyTitleLegend(chart, input);
  const preferredName = String(input.name || `ConnectorChart_${Date.now().toString(36)}`);
  const shapeName = wpsConnectorEtSetShapeName(shape, preferredName);
  const shapeIndex = Number(wpsConnectorMember(anchor.sheet.Shapes, "Count") || 0);
  const verification = wpsConnectorEtVerifyOverlayObject(anchor.sheet, { name: shapeName, kind: "chart" });
  return {
    host: "et",
    createdChart: true,
    chartType,
    shapeName,
    shapeIndex,
    address: anchor.address,
    sheetName: String(wpsConnectorMember(anchor.sheet, "Name") || input.sheetName || ""),
    dataRange: input.dataRange,
    categoryRange: input.categoryRange || "",
    seriesRanges: Array.isArray(input.seriesRanges) ? input.seriesRanges : [],
    title: input.title || "",
    legendPosition: input.legendPosition || "none",
    width,
    height,
    verification,
  };
}
function wpsConnectorEtPictureInventory(sheet){
  const shapes=sheet.Shapes,n=wpsConnectorMember(shapes,"Count"),result=[];
  if(!shapes||!Number.isInteger(n)||n<0||n>100)throw Error("Native shape inventory must be complete and <=100 shapes.");
  for(let i=1;i<=n;i++){
    const shape=shapes.Item(i),name=wpsConnectorMember(shape,"Name"),type=wpsConnectorMember(shape,"Type"),left=wpsConnectorMember(shape,"Left"),top=wpsConnectorMember(shape,"Top"),width=wpsConnectorMember(shape,"Width"),height=wpsConnectorMember(shape,"Height");
    if(typeof name!=="string"||!name||!Number.isInteger(type)||![left,top,width,height].every(Number.isFinite))throw Error("Native shape identity or geometry unreadable.");
    result.push({name,type,left,top,width,height,shape});
  }
  if(new Set(result.map(x=>x.name.toLowerCase())).size!==n)throw Error("Native shape names are not unique.");
  return result.sort((a,b)=>a.name.localeCompare(b.name));
}
function wpsConnectorEtPictureSheetContent(sheet){
  const used=wpsConnectorMember(sheet,"UsedRange"),row=wpsConnectorMember(used,"Row"),column=wpsConnectorMember(used,"Column"),nr=wpsConnectorMember(wpsConnectorMember(used,"Rows"),"Count"),nc=wpsConnectorMember(wpsConnectorMember(used,"Columns"),"Count");
  if(![row,column,nr,nc].every(x=>Number.isInteger(x)&&x>=1)||nr*nc>10000)throw Error("Native used-range proof exceeds 10000 cells or is unreadable.");
  const v=wpsConnectorMember(used,"Value2"),f=wpsConnectorMember(used,"Formula"),shape={rowCount:nr,columnCount:nc};
  if(v===undefined||f===undefined)throw Error("Native cell values/formulas unavailable.");
  const values=wpsConnectorEtTryMatrix(v,shape),formulas=wpsConnectorEtTryMatrix(f,shape),valid=x=>x===null||typeof x==="string"||typeof x==="boolean"||Number.isFinite(x);
  if(!values||!formulas||![values,formulas].every(m=>m.every(r=>r.every(valid))))throw Error("Native cell matrix incomplete.");
  return JSON.stringify({row,column,nr,nc,values,formulas});
}
function wpsConnectorEtReadPicturesVerified(input={}){
  if(typeof input.sheetName!=="string"||!input.sheetName.trim())wpsConnectorFail("SHEET_IMAGE_ARGUMENT","Exact sheetName required.");
  const sheet=wpsConnectorSheet(input);if(wpsConnectorMember(sheet,"Name")!==input.sheetName)wpsConnectorFail("SHEET_IMAGE_ARGUMENT","Exact worksheet identity required.");
  const images=wpsConnectorEtPictureInventory(sheet).filter(x=>x.type===13).map(({shape,...item})=>item);
  return {host:"et",sheetName:input.sheetName,images,coverage:"completeEmbeddedPictures",verification:{ok:true,status:"passed"}};
}
function wpsConnectorEtPictureVerified(input={},insert){
  const core=globalThis.ConnectorIncremental,plan=core.verifiedSheetImagePlan(input,insert),sheet=wpsConnectorSheet(plan),close=core.sheetImageClose;
  const fail=(code,message,possiblyApplied=false)=>wpsConnectorFail(code,message,{sheetName:plan.sheetName,name:plan.name,possiblyApplied,replay:false});
  const guard=()=>!input.__wpsConnectorTarget?.documentKey||wpsConnectorScope().documentKey===input.__wpsConnectorTarget.documentKey;
  const plain=x=>x.map(({shape,...item})=>item),lock=shape=>{const v=wpsConnectorMember(shape,"LockAspectRatio");if(v===true||v===-1)return true;if(v===false||v===0)return false;throw Error("Native aspect lock unreadable.");};
  if(!guard()||input.operationScope?.mode==="selection"||wpsConnectorMember(sheet,"Name")!==plan.sheetName)fail("SHEET_IMAGE_ARGUMENT","Exact worksheet and bound document required.");
  let before,content,existing,left,top,priorLock;
  try{before=wpsConnectorEtPictureInventory(sheet);content=wpsConnectorEtPictureSheetContent(sheet);existing=before.find(x=>x.name.toLowerCase()===plan.name.toLowerCase());
    if(insert){if(existing)throw Error("Shape name already exists.");const anchor=sheet.Range(plan.address);left=wpsConnectorMember(anchor,"Left");top=wpsConnectorMember(anchor,"Top");
      if(!Number.isFinite(left)||!Number.isFinite(top)||typeof sheet.Shapes.AddPicture!=="function"||typeof input.materialPath!=="string"||!/[\/\\]connector-suite-img-[^/\\]+[\/\\][0-9a-f-]+\.(png|jpg)$/i.test(input.materialPath)||!input.materialMeta||!/^([0-9a-f]{64})$/.test(input.materialMeta.sha256))throw Error("Native insertion, private staged image or exact anchor unavailable.");
    }else{if(!existing||existing.name!==plan.name||existing.type!==13||!close(existing.width,plan.expectedWidth)||!close(existing.height,plan.expectedHeight))throw Error("Exact embedded picture or expected dimensions differ.");left=existing.left;top=existing.top;priorLock=lock(existing.shape);}
  }catch(e){fail("SHEET_IMAGE_PREFLIGHT_REFUSED",e.message+" Nothing written.");}
  if(!guard())fail("SHEET_IMAGE_PREFLIGHT_REFUSED","Bound document changed; nothing written.");
  try{
    let shape;
    if(insert){
      const returned=sheet.Shapes.AddPicture(input.materialPath,false,true,left,top,plan.width,plan.height); // one native call only, embedded, no fallback
      const added=wpsConnectorEtPictureInventory(sheet),oldNames=new Set(before.map(x=>x.name)),newEntries=added.filter(x=>!oldNames.has(x.name));
      if(added.length!==before.length+1||newEntries.length!==1||newEntries[0].type!==13||!close(newEntries[0].left,left)||!close(newEntries[0].top,top)||JSON.stringify(plain(added.filter(x=>oldNames.has(x.name))))!==JSON.stringify(plain(before)))throw Error("Native inventory failed to identify one new embedded anchored picture.");
      shape=newEntries[0].shape;priorLock=lock(shape);if(returned&&wpsConnectorMember(returned,"Name")!==newEntries[0].name)throw Error("Returned picture identity differs from inventory.");shape.Name=plan.name;
    }else shape=existing.shape;
    shape.LockAspectRatio=0;shape.Width=plan.width;shape.Height=plan.height;shape.LockAspectRatio=priorLock?-1:0;
    const after=wpsConnectorEtPictureInventory(sheet),item=after.find(x=>x.name===plan.name),others=before.filter(x=>x.name!==plan.name);
    if(!guard()||after.length!==before.length+(insert?1:0)||!item||item.type!==13||!close(item.left,left)||!close(item.top,top)||!close(item.width,plan.width)||!close(item.height,plan.height)||lock(item.shape)!==priorLock||JSON.stringify(plain(after.filter(x=>x.name!==plan.name)))!==JSON.stringify(plain(others))||wpsConnectorEtPictureSheetContent(sheet)!==content)throw Error("Picture geometry/type, unrelated shapes or worksheet data differ.");
    return {host:"et",sheetName:plan.sheetName,image:plain([item])[0],inserted:insert,formatted:!insert,...(insert?{materialDigest:input.materialMeta.sha256}:{}),verification:{ok:true,status:"passed",embedded:true,embeddedTypeVerified:true,geometryVerified:true,otherShapesPreserved:true,targetSheetValuesAndFormulasPreserved:true,sourceBytesReRead:false}};
  }catch(e){fail("SHEET_IMAGE_WRITE_UNVERIFIED","Native picture may have changed: "+e.message+" Inspect before retry; no replay.",true);}
}
function wpsConnectorEtPictureSource(input = {}) {
  const source = String(input.imagePath || input.imageUrl || "").trim();
  if (!source) wpsConnectorFail("INVALID_ARGUMENT", "imagePath or imageUrl is required.", { fields: ["imagePath", "imageUrl"] });
  return source;
}
function wpsConnectorEtAddPictureShape(sheet, source, left, top, input = {}) {
  const shapes = sheet.Shapes;
  const before = Number(wpsConnectorMember(shapes, "Count") || 0);
  const defaultWidth = input.width === undefined ? 160 : wpsConnectorPositiveNumber(input.width, "width");
  const defaultHeight = input.height === undefined ? 120 : wpsConnectorPositiveNumber(input.height, "height");
  const errors = [];
  const attempts = [
    ["Shapes.AddPicture(full)", () => wpsConnectorMember(shapes, "AddPicture", source, false, true, left, top, defaultWidth, defaultHeight)],
    ["Shapes.AddPicture(simple)", () => wpsConnectorMember(shapes, "AddPicture", source, false, true, left, top)],
    ["Shapes.AddPicture(source)", () => wpsConnectorMember(shapes, "AddPicture", source)],
  ];
  for (const [label, attempt] of attempts) {
    try {
      const created = attempt();
      if (created) return created;
      const last = wpsConnectorEtLastShape(sheet, before);
      if (last) return last;
    } catch (error) {
      errors.push({ attempt: label, message: error?.message || String(error) });
    }
  }
  try {
    const pictures = wpsConnectorMember(sheet, "Pictures");
    if (pictures && typeof wpsConnectorMember(pictures, "Insert") === "function") {
      const inserted = wpsConnectorMember(pictures, "Insert", source);
      if (inserted) return inserted;
      const last = wpsConnectorEtLastShape(sheet, before);
      if (last) return last;
    }
  } catch (error) {
    errors.push({ attempt: "Pictures.Insert", message: error?.message || String(error) });
  }
  wpsConnectorFail("PICTURE_INSERT_FAILED", "WPS Spreadsheet did not insert the picture. For URLs, pass a local imagePath when the host cannot load the URL.", { source, attempts: errors });
}
function wpsConnectorEtInsertPicture(input = {}) {
  const source = wpsConnectorEtPictureSource(input);
  const anchor = wpsConnectorEtAnchor(input);
  const shape = wpsConnectorEtAddPictureShape(anchor.sheet, source, anchor.left, anchor.top, input);
  const preferredName = String(input.name || `ConnectorPicture_${Date.now().toString(36)}`);
  const shapeName = wpsConnectorEtSetShapeName(shape, preferredName);
  const applied = [];
  if (typeof input.lockAspectRatio === "boolean") {
    try { shape.LockAspectRatio = input.lockAspectRatio ? -1 : 0; applied.push("lockAspectRatio"); } catch {}
  }
  if (input.width !== undefined) { try { shape.Width = wpsConnectorPositiveNumber(input.width, "width"); applied.push("width"); } catch {} }
  if (input.height !== undefined) { try { shape.Height = wpsConnectorPositiveNumber(input.height, "height"); applied.push("height"); } catch {} }
  const shapeIndex = Number(wpsConnectorMember(anchor.sheet.Shapes, "Count") || 0);
  const verification = wpsConnectorEtVerifyOverlayObject(anchor.sheet, { name: shapeName, kind: "picture" });
  return {
    host: "et",
    insertedPicture: true,
    shapeName,
    shapeIndex,
    address: anchor.address,
    sheetName: String(wpsConnectorMember(anchor.sheet, "Name") || input.sheetName || ""),
    source,
    sourceType: input.imagePath ? "path" : "url",
    width: input.width,
    height: input.height,
    lockAspectRatio: input.lockAspectRatio === undefined ? true : input.lockAspectRatio,
    applied,
    verification,
  };
}
function wpsConnectorEtColorValue(value) {
  const text = String(value || "").trim();
  if (!text) wpsConnectorFail("INVALID_ARGUMENT", "color is required.", { field: "color" });
  if (/^#[0-9a-f]{6}$/i.test(text)) {
    const number = parseInt(text.slice(1), 16);
    return (number & 255) | (((number >> 8) & 255) << 8) | (((number >> 16) & 255) << 16);
  }
  return text;
}
function wpsConnectorEtSetShapeText(shape, text) {
  if (text === undefined || text === null) return false;
  try {
    const textFrame = wpsConnectorMember(shape, "TextFrame");
    const characters = textFrame ? wpsConnectorMember(textFrame, "Characters") : null;
    if (characters) { characters.Text = String(text); return true; }
  } catch {}
  try { shape.Text = String(text); return true; } catch {}
  try { wpsConnectorMember(shape, "Text", String(text)); return true; } catch {}
  return false;
}
function wpsConnectorEtApplyShapeStyle(shape, input = {}) {
  const applied = [];
  if (input.fillColor !== undefined) {
    const color = wpsConnectorEtColorValue(input.fillColor);
    try { shape.Fill.ForeColor.RGB = color; applied.push("fillColor"); }
    catch { try { shape.Fill.ForeColor = color; applied.push("fillColor"); } catch {} }
  }
  if (input.lineColor !== undefined) {
    const color = wpsConnectorEtColorValue(input.lineColor);
    try { shape.Line.ForeColor.RGB = color; applied.push("lineColor"); }
    catch { try { shape.Line.ForeColor = color; applied.push("lineColor"); } catch {} }
  }
  if (input.width !== undefined) { try { shape.Width = wpsConnectorPositiveNumber(input.width, "width"); applied.push("width"); } catch {} }
  if (input.height !== undefined) { try { shape.Height = wpsConnectorPositiveNumber(input.height, "height"); applied.push("height"); } catch {} }
  return applied;
}
function wpsConnectorEtAddShape(sheet, info, left, top, width, height) {
  const shapes = sheet.Shapes;
  const before = Number(wpsConnectorMember(shapes, "Count") || 0);
  const errors = [];
  const attempts = [];
  if (info.textBox) {
    attempts.push(["Shapes.AddTextbox", () => wpsConnectorMember(shapes, "AddTextbox", 1, left, top, width, height)]);
    attempts.push(["Shapes.AddShape(17)", () => wpsConnectorMember(shapes, "AddShape", 17, left, top, width, height)]);
    attempts.push(["Shapes.AddShape(202)", () => wpsConnectorMember(shapes, "AddShape", 202, left, top, width, height)]);
  } else {
    attempts.push([`Shapes.AddShape(${info.autoShapeType})`, () => wpsConnectorMember(shapes, "AddShape", info.autoShapeType, left, top, width, height)]);
  }
  for (const [label, attempt] of attempts) {
    try {
      const created = attempt();
      if (created) return created;
      const last = wpsConnectorEtLastShape(sheet, before);
      if (last) return last;
    } catch (error) {
      errors.push({ attempt: label, message: error?.message || String(error) });
    }
  }
  wpsConnectorFail("SHAPE_INSERT_FAILED", "WPS Spreadsheet did not insert the shape.", { shapeType: info.type, attempts: errors });
}
function wpsConnectorEtInsertShapeVerified(input={}){
  const core=globalThis.ConnectorIncremental,plan=core.verifiedSheetImagePlan(input,true),close=core.sheetImageClose,sheet=wpsConnectorSheet(plan);
  const fail=(code,message,possiblyApplied=false)=>wpsConnectorFail(code,message,{sheetName:plan.sheetName,name:plan.name,possiblyApplied,replay:false});
  const guard=()=>!input.__wpsConnectorTarget?.documentKey||wpsConnectorScope().documentKey===input.__wpsConnectorTarget.documentKey;
  const colors={};for(const k of ["fillColor","lineColor"]){if(input[k]!==undefined){if(typeof input[k]!=="string"||!/^#[0-9a-f]{6}$/i.test(input[k]))fail("SHEET_SHAPE_ARGUMENT","Explicit #RRGGBB colors only.");colors[k]=wpsConnectorColorValue(input[k]);}}
  const shapeType=input.shapeType==="rectangle"?1:input.shapeType==="oval"?9:null;
  if(!shapeType||!guard()||input.operationScope?.mode==="selection"||wpsConnectorMember(sheet,"Name")!==plan.sheetName)fail("SHEET_SHAPE_ARGUMENT","Explicit rectangle or oval and exact worksheet only.");
  const plain=x=>x.map(({shape,...item})=>item),readColor=(shape,prop)=>{const style=wpsConnectorMember(shape,prop),visible=wpsConnectorMember(style,"Visible"),color=wpsConnectorMember(wpsConnectorMember(style,"ForeColor"),"RGB");if(!style||!Number.isInteger(color)||color<0||color>16777215||(visible!==true&&visible!==-1&&visible!==false&&visible!==0))throw Error("Native "+prop+" RGB/visibility unreadable.");return {color,visible:visible===true||visible===-1};};
  let before,content,left,top;
  try{before=wpsConnectorEtPictureInventory(sheet);content=wpsConnectorEtPictureSheetContent(sheet);if(before.some(x=>x.name.toLowerCase()===plan.name.toLowerCase()))throw Error("Shape name already exists.");const anchor=sheet.Range(plan.address);left=wpsConnectorMember(anchor,"Left");top=wpsConnectorMember(anchor,"Top");if(!Number.isFinite(left)||!Number.isFinite(top)||typeof sheet.Shapes.AddShape!=="function")throw Error("Native geometric shape insertion or exact anchor unavailable.");}catch(e){fail("SHEET_SHAPE_PREFLIGHT_REFUSED",e.message+" Nothing written.");}
  if(!guard())fail("SHEET_SHAPE_PREFLIGHT_REFUSED","Bound document changed; nothing written.");
  try{
    const returned=sheet.Shapes.AddShape(shapeType,left,top,plan.width,plan.height); // exactly one native creation
    const added=wpsConnectorEtPictureInventory(sheet),oldNames=new Set(before.map(x=>x.name)),newEntries=added.filter(x=>!oldNames.has(x.name));
    if(added.length!==before.length+1||newEntries.length!==1||newEntries[0].type!==1||wpsConnectorMember(newEntries[0].shape,"AutoShapeType")!==shapeType||!close(newEntries[0].left,left)||!close(newEntries[0].top,top)||!close(newEntries[0].width,plan.width)||!close(newEntries[0].height,plan.height)||JSON.stringify(plain(added.filter(x=>oldNames.has(x.name))))!==JSON.stringify(plain(before)))throw Error("Native inventory does not establish one exact nonlinked geometric shape.");
    const shape=newEntries[0].shape;if(returned&&wpsConnectorMember(returned,"Name")!==newEntries[0].name)throw Error("Returned shape identity differs from inventory.");
    for(const k of Object.keys(colors))readColor(shape,k==="fillColor"?"Fill":"Line");
    shape.Name=plan.name;
    if(colors.fillColor!==undefined){if(typeof shape.Fill.Solid!=="function")throw Error("Native solid fill unavailable.");shape.Fill.Solid();shape.Fill.Visible=-1;shape.Fill.ForeColor.RGB=colors.fillColor;}
    if(colors.lineColor!==undefined){shape.Line.Visible=-1;shape.Line.ForeColor.RGB=colors.lineColor;}
    const after=wpsConnectorEtPictureInventory(sheet),item=after.find(x=>x.name===plan.name),styles={};
    if(!guard()||after.length!==before.length+1||!item||item.type!==1||wpsConnectorMember(item.shape,"AutoShapeType")!==shapeType||!close(item.left,left)||!close(item.top,top)||!close(item.width,plan.width)||!close(item.height,plan.height)||JSON.stringify(plain(after.filter(x=>x.name!==plan.name)))!==JSON.stringify(plain(before))||wpsConnectorEtPictureSheetContent(sheet)!==content)throw Error("Native shape geometry/type, unrelated shapes or worksheet data differ.");
    for(const k of Object.keys(colors)){const result=readColor(item.shape,k==="fillColor"?"Fill":"Line");if(!result.visible||result.color!==colors[k]||k==="fillColor"&&wpsConnectorMember(item.shape.Fill,"Type")!==1)throw Error("Native solid fill/line RGB or visibility differs.");styles[k]=input[k].toUpperCase();}
    return {host:"et",sheetName:plan.sheetName,shape:{...plain([item])[0],shapeType:input.shapeType,...styles},inserted:true,verification:{ok:true,status:"passed",nativeAutoShapeTypeVerified:true,geometryVerified:true,otherShapesPreserved:true,targetSheetValuesAndFormulasPreserved:true,verifiedColors:styles}};
  }catch(e){fail("SHEET_SHAPE_WRITE_UNVERIFIED","Native geometric shape may have been inserted: "+e.message+" Inspect before retry; no replay.",true);}
}
function wpsConnectorEtInsertShape(input = {}) {
  const shapeInfo = wpsConnectorEtShapeTypeInfo(input.shapeType);
  const anchor = wpsConnectorEtAnchor(input);
  const width = input.width === undefined
    ? (shapeInfo.type === "textBox" ? 160 : shapeInfo.type === "line" ? 120 : 120)
    : wpsConnectorPositiveNumber(input.width, "width");
  const height = input.height === undefined
    ? (shapeInfo.type === "textBox" ? 80 : shapeInfo.type === "line" ? 20 : 80)
    : wpsConnectorPositiveNumber(input.height, "height");
  const shape = wpsConnectorEtAddShape(anchor.sheet, shapeInfo, anchor.left, anchor.top, width, height);
  const preferredName = String(input.name || `ConnectorShape_${Date.now().toString(36)}`);
  const shapeName = wpsConnectorEtSetShapeName(shape, preferredName);
  const textApplied = wpsConnectorEtSetShapeText(shape, input.text);
  const applied = wpsConnectorEtApplyShapeStyle(shape, input);
  if (textApplied) applied.unshift("text");
  const shapeIndex = Number(wpsConnectorMember(anchor.sheet.Shapes, "Count") || 0);
  const verification = wpsConnectorEtVerifyOverlayObject(anchor.sheet, { name: shapeName, kind: "shape" });
  return {
    host: "et",
    insertedShape: true,
    shapeName,
    shapeIndex,
    address: anchor.address,
    sheetName: String(wpsConnectorMember(anchor.sheet, "Name") || input.sheetName || ""),
    shapeType: shapeInfo.type,
    text: input.text || "",
    width,
    height,
    fillColor: input.fillColor || "",
    lineColor: input.lineColor || "",
    applied,
    verification,
  };
}

function wpsConnectorEtShapeText(shape) {
  const attempts = [
    () => wpsConnectorMember(wpsConnectorMember(shape, "TextFrame"), "Characters")?.Text,
    () => wpsConnectorMember(wpsConnectorMember(wpsConnectorMember(shape, "TextFrame2"), "TextRange"), "Text"),
    () => wpsConnectorMember(shape, "Text"),
  ];
  for (const attempt of attempts) {
    try { const value = attempt(); if (value !== undefined && value !== null && String(value)) return String(value); } catch {}
  }
  const chartTitle = wpsConnectorEtChartTitle(shape);
  if (chartTitle) return chartTitle;
  return "";
}
function wpsConnectorEtSheetOverlays(input = {}) {
  const sheet = wpsConnectorSheet(input);
  const maxItems = input.maxItems === undefined ? 200 : wpsConnectorInteger(input.maxItems, "maxItems", 1);
  const shapes = [];
  const comments = [];
  const validations = [];
  try {
    const collection = sheet.Shapes;
    const count = Number(wpsConnectorMember(collection, "Count") || 0);
    for (let i = 1; i <= Math.min(count, maxItems); i += 1) {
      const shape = collection.Item(i);
      shapes.push(wpsConnectorEtShapeItem(shape, i, String(wpsConnectorMember(sheet, "Name") || "")));
    }
  } catch (error) { shapes.warning = error.message; }
  try {
    const collection = sheet.Comments;
    const count = Number(wpsConnectorMember(collection, "Count") || 0);
    for (let i = 1; i <= Math.min(count, maxItems); i += 1) {
      const comment = collection.Item(i);
      let text = "";
      try { text = String(typeof comment.Text === "function" ? comment.Text() : wpsConnectorMember(comment, "Text") || ""); } catch {}
      let address = "";
      try { address = wpsConnectorEtAddress(wpsConnectorMember(comment, "Parent")); } catch {}
      comments.push({ index: i, address, text, visible: wpsConnectorMember(comment, "Visible") });
    }
  } catch (error) { comments.warning = error.message; }
  if (input.includeValidation !== false) {
    try {
      const used = sheet.UsedRange;
      const rows = Math.min(Number(wpsConnectorMember(wpsConnectorMember(used, "Rows"), "Count") || 0), Number(input.maxRows || 80));
      const cols = Math.min(Number(wpsConnectorMember(wpsConnectorMember(used, "Columns"), "Count") || 0), Number(input.maxColumns || 40));
      for (let r = 1; r <= rows; r += 1) for (let c = 1; c <= cols; c += 1) {
        try {
          const cell = used.Cells.Item(r, c);
          const validation = cell.Validation;
          const title = String(wpsConnectorMember(validation, "InputTitle") || "");
          const message = String(wpsConnectorMember(validation, "InputMessage") || "");
          if (title || message) validations.push({ address: wpsConnectorEtAddress(cell), title, message });
        } catch {}
      }
    } catch (error) { validations.warning = error.message; }
  }
  return { host: "et", sheetName: String(wpsConnectorMember(sheet, "Name") || input.sheetName || ""), shapes, comments, validations, counts: { shapes: shapes.length, comments: comments.length, validations: validations.length } };
}
function wpsConnectorEtOverlayMatches(item, query) {
  const q = String(query || "").trim().toLowerCase();
  if (!q) return false;
  return [item.name, item.text, item.title, item.message, item.address].some((value) => String(value || "").toLowerCase().includes(q));
}
function wpsConnectorEtDeleteSheetOverlays(input = {}) {
  const query = String(input.query || input.text || "").trim();
  if (!query && input.deleteAll !== true) wpsConnectorFail("INVALID_ARGUMENT", "query is required unless deleteAll is true.", { query });
  const sheet = wpsConnectorSheet(input);
  const dryRun = input.dryRun === true;
  const deleted = { shapes: [], comments: [], validations: [] };
  const matches = (item) => input.deleteAll === true || wpsConnectorEtOverlayMatches(item, query);
  try {
    const collection = sheet.Shapes;
    for (let i = Number(wpsConnectorMember(collection, "Count") || 0); i >= 1; i -= 1) {
      const shape = collection.Item(i);
      const item = { index: i, name: String(wpsConnectorMember(shape, "Name") || ""), text: wpsConnectorEtShapeText(shape) };
      if (matches(item)) { deleted.shapes.push(item); if (!dryRun && typeof shape.Delete === "function") shape.Delete(); }
    }
  } catch (error) { deleted.shapeWarning = error.message; }
  try {
    const collection = sheet.Comments;
    for (let i = Number(wpsConnectorMember(collection, "Count") || 0); i >= 1; i -= 1) {
      const comment = collection.Item(i);
      let text = "";
      try { text = String(typeof comment.Text === "function" ? comment.Text() : wpsConnectorMember(comment, "Text") || ""); } catch {}
      let address = "";
      try { address = wpsConnectorEtAddress(wpsConnectorMember(comment, "Parent")); } catch {}
      const item = { index: i, address, text };
      if (matches(item)) { deleted.comments.push(item); if (!dryRun && typeof comment.Delete === "function") comment.Delete(); }
    }
  } catch (error) { deleted.commentWarning = error.message; }
  try {
    const used = sheet.UsedRange;
    const rows = Math.min(Number(wpsConnectorMember(wpsConnectorMember(used, "Rows"), "Count") || 0), Number(input.maxRows || 200));
    const cols = Math.min(Number(wpsConnectorMember(wpsConnectorMember(used, "Columns"), "Count") || 0), Number(input.maxColumns || 80));
    for (let r = 1; r <= rows; r += 1) for (let c = 1; c <= cols; c += 1) {
      try {
        const cell = used.Cells.Item(r, c);
        const validation = cell.Validation;
        const item = { address: wpsConnectorEtAddress(cell), title: String(wpsConnectorMember(validation, "InputTitle") || ""), message: String(wpsConnectorMember(validation, "InputMessage") || "") };
        if ((item.title || item.message) && matches(item)) {
          deleted.validations.push(item);
          if (!dryRun) { try { validation.InputTitle = ""; } catch {} try { validation.InputMessage = ""; } catch {} }
        }
      } catch {}
    }
  } catch (error) { deleted.validationWarning = error.message; }
  return { host: "et", deleted: !dryRun, dryRun, query, sheetName: String(wpsConnectorMember(sheet, "Name") || input.sheetName || ""), ...deleted, counts: { shapes: deleted.shapes.length, comments: deleted.comments.length, validations: deleted.validations.length } };
}

function wpsConnectorEtListWorksheets() {
  const app = wpsConnectorApp();
  const sheets = app.Worksheets || app.ActiveWorkbook?.Worksheets;
  const count = Number(wpsConnectorMember(sheets, "Count") || 0);
  const items = [];
  for (let i = 1; i <= count; i += 1) {
    const sheet = sheets.Item(i);
    const visibility=wpsConnectorEtVisibilityValue(wpsConnectorMember(sheet,"Visible"));
    items.push({ index: i, name: String(wpsConnectorMember(sheet, "Name") || ""), active: sheet === app.ActiveSheet, ...(visibility?{visibility}:{}) });
  }
  return { host: "et", count, worksheets: items };
}
function wpsConnectorEtAddWorksheet(input = {}) {
  const app = wpsConnectorApp();
  const sheets = app.Worksheets || app.ActiveWorkbook?.Worksheets;
  const sheet = wpsConnectorMember(sheets, "Add") || sheets.Add();
  const name = input.name || input.sheetName;
  if (name) sheet.Name = name;
  if (input.activate !== false && typeof sheet.Activate === "function") sheet.Activate();
  return { host: "et", sheetName: String(wpsConnectorMember(sheet, "Name") || name || ""), added: true };
}
// Official WPS ET WorksheetView.DisplayGridlines is scoped to its Sheet.
// Prefer exact SheetViews.Item(...).Sheet.Name; do not guess view index or
// activate another worksheet. Window fallback is only for the verified active sheet.
// WPS official XlSheetVisibility: visible=-1, hidden=0, veryHidden=2.
function wpsConnectorEtVisibilityValue(v){
  if(v===-1||v===true)return "Visible";
  if(v===0||v===false)return "Hidden";
  if(v===2)return "VeryHidden";
  return null;
}
function wpsConnectorEtSetWorksheetVisibility(input={}){
  const fail=(code,message,possiblyApplied=false)=>wpsConnectorFail(code,message,{sheetName:input.sheetName,possiblyApplied});
  if(typeof input.sheetName!=="string"||!input.sheetName.trim()||input.sheetName!==input.sheetName.trim()||typeof input.visible!=="boolean")fail("VISIBILITY_ARGUMENT","Exact sheetName and boolean visible are required.");
  const system=n=>/^__(WPS|DSH)_.*__$/i.test(n);
  if(system(input.sheetName))fail("VISIBILITY_REFUSED","System worksheet cannot be changed.");
  const guard=()=>{if(!input.__wpsConnectorTarget?.documentKey)return true;const scope=wpsConnectorScope();return scope.host==="et"&&scope.documentKey===input.__wpsConnectorTarget.documentKey;};
  const inventory=()=>{
    const sheets=wpsConnectorWorksheets(),count=wpsConnectorMember(sheets,"Count");
    if(!Number.isInteger(count)||count<1||count>200)throw Error("Worksheet inventory unavailable");
    const result=[];
    for(let i=1;i<=count;i++){
      const sheet=sheets.Item(i),name=wpsConnectorMember(sheet,"Name"),visibility=wpsConnectorEtVisibilityValue(wpsConnectorMember(sheet,"Visible"));
      if(typeof name!=="string"||!name||!visibility||result.some(x=>x.name===name))throw Error("Worksheet visibility inventory incomplete");
      result.push({name,visibility,sheet});
    }return result;
  };
  if(!guard())fail("VISIBILITY_TARGET_MISMATCH","Document identity changed.");
  let before;try{before=inventory()}catch{fail("VISIBILITY_UNAVAILABLE","Native visibility inventory incomplete; nothing changed.");}
  const target=before.find(x=>x.name===input.sheetName),desired=input.visible?"Visible":"Hidden";
  if(!target||target.visibility==="VeryHidden")fail("VISIBILITY_REFUSED","Only an ordinary named worksheet can be changed; VeryHidden is protected.");
  if(!input.visible&&target.visibility==="Visible"&&!before.some(x=>x.name!==target.name&&!system(x.name)&&x.visibility==="Visible"))fail("VISIBILITY_REFUSED","Cannot hide the last visible ordinary worksheet.");
  const changed=target.visibility!==desired;
  if(!guard())fail("VISIBILITY_TARGET_MISMATCH","Document identity changed before assignment.");
  if(changed)try{target.sheet.Visible=input.visible?-1:0;}catch{fail("VISIBILITY_WRITE_UNVERIFIED","Native visibility assignment failed; inspect before any retry.",true);}
  let after;try{after=inventory()}catch{fail("VISIBILITY_WRITE_UNVERIFIED","Native readback unavailable; inspect before any retry.",changed);}
  if(!guard()||after.length!==before.length||after.some((x,i)=>x.name!==before[i].name||x.visibility!==(x.name===target.name?desired:before[i].visibility)))fail("VISIBILITY_WRITE_UNVERIFIED","Worksheet inventory differs; inspect before any retry.",changed);
  return {host:"et",sheetName:target.name,visibility:desired,previousVisibility:target.visibility,changed,scope:"Worksheet.Visible",verification:{ok:true,status:"passed",otherWorksheetsVerified:true,worksheetCount:after.length}};
}
function wpsConnectorEtSetGridlines(input={}){
  const fail=(code,message,details={})=>wpsConnectorFail(code,message,{sheetName:input.sheetName,...details});
  if(typeof input.sheetName!=="string"||!input.sheetName.trim()||input.sheetName!==input.sheetName.trim()||typeof input.showGridlines!=="boolean")fail("INVALID_ARGUMENT","Explicit sheetName and boolean showGridlines required.",{possiblyApplied:false});
  const app=wpsConnectorApp();
  const guardDocument=()=>{if(input.__wpsConnectorTarget?.documentKey){const scope=wpsConnectorScope();return scope.host==="et"&&scope.documentKey===input.__wpsConnectorTarget.documentKey;}return true;};
  if(!guardDocument())fail("GRIDLINES_TARGET_MISMATCH","Document identity changed.",{possiblyApplied:false});
  const target=wpsConnectorSheet({sheetName:input.sheetName});
  if(wpsConnectorMember(target,"Name")!==input.sheetName)fail("GRIDLINES_TARGET_MISMATCH","Exact worksheet identity required.",{possiblyApplied:false});
  const bool=v=>v===true||v===-1||v===1?true:v===false||v===0?false:null;
  const window=wpsConnectorMember(app,"ActiveWindow");
  if(!window)fail("GRIDLINES_UNAVAILABLE","No native worksheet window.",{possiblyApplied:false});
  const nameOf=view=>String(wpsConnectorMember(wpsConnectorMember(view,"Sheet"),"Name")||"");
  const viewState=view=>bool(wpsConnectorMember(view,"DisplayGridlines"));
  let view=null,route=null,before=null,others=null;
  try{
    const views=wpsConnectorMember(window,"SheetViews"),infos=wpsConnectorWorksheetInfos(wpsConnectorWorksheets());
    if(views&&typeof views.Item==="function"&&infos.length>0&&infos.length<=100){
      const entries=[];for(const info of infos){
        const v=views.Item(info.index),name=nameOf(v),state=viewState(v);
        if(name!==info.name||state===null)throw Error("Incomplete native worksheet view inventory");
        entries.push({name,view:v,state});
      }
      const match=entries.find(x=>x.name===input.sheetName);
      if(match){view=match.view;before=match.state;route="WorksheetView.DisplayGridlines";others=entries.filter(x=>x!==match);}
    }
  }catch{}
  const activeName=()=>String(wpsConnectorMember(wpsConnectorMember(app,"ActiveSheet"),"Name")||"");
  if(!view){
    if(activeName()!==input.sheetName)fail("GRIDLINES_ACTIVE_SHEET_REQUIRED","Exact native sheet view unavailable. Select the named worksheet before retrying; no view changed.",{possiblyApplied:false});
    try{const activeView=wpsConnectorMember(window,"ActiveSheetView");if(activeView&&nameOf(activeView)===input.sheetName){const state=viewState(activeView);if(state!==null){view=activeView;before=state;route="ActiveSheetView.DisplayGridlines";}}}catch{}
    if(!view){try{const state=viewState(window);if(state!==null){view=window;before=state;route="ActiveWindow.DisplayGridlines";}}catch{}}
  }
  if(!view||before===null)fail("GRIDLINES_UNAVAILABLE","Native gridline state unavailable; no view changed.",{possiblyApplied:false});
  const checkIdentity=()=>{
    if(!guardDocument())return false;
    if(route==="WorksheetView.DisplayGridlines")return nameOf(view)===input.sheetName;
    return activeName()===input.sheetName&&(route!=="ActiveSheetView.DisplayGridlines"||nameOf(view)===input.sheetName);
  };
  if(!checkIdentity())fail("GRIDLINES_TARGET_MISMATCH","Target worksheet view changed before assignment.",{possiblyApplied:false});
  const changed=before!==input.showGridlines;
  if(changed){
    try{view.DisplayGridlines=input.showGridlines;}catch(e){fail("GRIDLINES_WRITE_UNVERIFIED","Native gridline write failed; inspect view, never replay blindly.",{possiblyApplied:true});}
  }
  let after=null,otherViewsVerified=false;
  try{
    if(checkIdentity())after=viewState(view);
    if(others)otherViewsVerified=others.every(x=>nameOf(x.view)===x.name&&viewState(x.view)===x.state);
  }catch{}
  if(after!==input.showGridlines||others&&!otherViewsVerified)fail("GRIDLINES_WRITE_UNVERIFIED","Native gridline state or other worksheet view differs; inspect, do not replay.",{possiblyApplied:changed,before,after,route});
  return {host:"et",sheetName:input.sheetName,showGridlines:after,previousShowGridlines:before,changed,scope:route,verification:{ok:true,status:"passed",otherViewsVerified,otherViewsNotRead:!others}};
}
function wpsConnectorEtRenameWorksheet(input = {}) {
  const sheet = wpsConnectorSheet({ sheetName: input.oldName });
  sheet.Name = input.newName;
  if (input.activate && typeof sheet.Activate === "function") sheet.Activate();
  return { host: "et", oldName: input.oldName, newName: input.newName, renamed: true };
}
// Restricted default-sheet deletion, same host boundary as the ordinary tool.
// An absent/unknown native property is never interpreted as an empty object.
function wpsConnectorEtDeleteBlankDefaultSheet(input){
  const refuse=(reason,details={})=>wpsConnectorFail("BLANK_SHEET_DELETE_REFUSED","Cannot prove explicitly authorized default Sheet1 is empty and unreferenced; nothing deleted.",{reason,sheetName:input.sheetName,possiblyApplied:false,...details});
  if(input.sheetName!=="Sheet1"||input.confirmBlank!==true||input.force!==undefined)refuse("explicit_default_sheet_confirmation_required");
  const began=Date.now(),guardBudget=()=>{if(Date.now()-began>5000)refuse("native_blank_proof_budget_reached");};
  const guardDocument=()=>{if(input.__wpsConnectorTarget?.documentKey){const scope=wpsConnectorScope();if(scope.host!=="et"||scope.documentKey!==input.__wpsConnectorTarget.documentKey)refuse("document_changed");}};guardDocument();
  const integer=(v,label,min=0)=>{if((typeof v!=="number"&&!(typeof v==="string"&&/^\d+$/.test(v)))||!Number.isSafeInteger(Number(v))||Number(v)<min)refuse("unreadable_native_property",{property:label});return Number(v);};
  const get=(o,k)=>{try{return wpsConnectorMember(o,k);}catch{refuse("unreadable_native_property",{property:k});}};
  const countCollection=(owner,label)=>{const value=get(owner,label);if(!value||typeof value!=="object"&&typeof value!=="function")refuse("unreadable_native_collection",{property:label});return {collection:value,count:integer(get(value,"Count"),label+".Count")};};
  const app=wpsConnectorApp(),book=app.ActiveWorkbook,sheets=wpsConnectorWorksheets();
  if(!book||!sheets)refuse("workbook_unavailable");
  const sheetCount=integer(get(sheets,"Count"),"Worksheets.Count",1),infos=wpsConnectorWorksheetInfos(sheets);
  if(infos.length!==sheetCount||infos.some(x=>!x.name)||new Set(infos.map(x=>x.name)).size!==sheetCount)refuse("worksheet_list_incomplete");
  const before=infos.map(x=>x.name),target=infos.find(x=>x.name===input.sheetName);
  if(!target||target.system||wpsConnectorIsSystemWorksheetName(target.name)||sheetCount<=1||infos.filter(x=>!x.system).length<=1)refuse("protected_or_last_user_sheet");
  const sheet=wpsConnectorSheet({sheetName:input.sheetName});
  if(get(sheet,"Name")!==input.sheetName)refuse("target_name_mismatch");
  const usedInfo=(source)=>{
    guardBudget();const range=get(source,"UsedRange");
    if(!range||typeof range!=="object"&&typeof range!=="function")refuse("used_range_unavailable");
    const row=integer(get(range,"Row"),"UsedRange.Row",1),column=integer(get(range,"Column"),"UsedRange.Column",1);
    const rows=integer(get(get(range,"Rows"),"Count"),"UsedRange.Rows.Count",1),columns=integer(get(get(range,"Columns"),"Count"),"UsedRange.Columns.Count",1);
    if(rows*columns>5000)refuse("used_range_too_large_for_blank_proof",{rows,columns});
    return {range,row,column,rows,columns};
  };
  const matrix=(range,key,rows,columns)=>{
    const value=get(range,key);
    // A legitimate scalar empty cell may be null or "". Undefined is unavailable.
    if(value===undefined)refuse("unreadable_native_matrix",{property:key});
    const out=wpsConnectorNormalizeValues(value);
    if(out.length!==rows||out.some(r=>!Array.isArray(r)||r.length!==columns||r.some(v=>v===undefined||v!==null&&typeof v!=="string"&&typeof v!=="number"&&typeof v!=="boolean")))refuse("incomplete_native_matrix",{property:key});
    return out;
  };
  const used=usedInfo(sheet);
  if(used.row!==1||used.column!==1||used.rows!==1||used.columns!==1)refuse("used_range_not_pristine_A1",{row:used.row,column:used.column,rows:used.rows,columns:used.columns});
  const empty=v=>v===null||v==="";
  if(!empty(matrix(used.range,"Value2",1,1)[0][0])||!empty(matrix(used.range,"Formula",1,1)[0][0]))refuse("nonempty_cell_or_formula");
  const merged=get(used.range,"MergeCells");if(merged!==false&&merged!==0)refuse("merge_state_not_proven_empty");
  // Existing native Shapes includes charts/embedded controls; also reject
  // independently exposed sheet collections which can carry meaningful state.
  for(const property of ["Shapes","Comments","Hyperlinks","ListObjects","PivotTables","QueryTables","Names"]){
    guardBudget();if(countCollection(sheet,property).count!==0)refuse("worksheet_object_present",{property});
  }
  // Formatting/validation alone can be meaningful even when cells are empty.
  // Query native all-sheet collections; no-match errors must be explicit.
  const allCells=get(sheet,"Cells");
  if(!allCells||countCollection(allCells,"FormatConditions").count!==0)refuse("conditional_format_present_or_unreadable");
  if(typeof allCells.SpecialCells!=="function")refuse("validation_proof_unavailable");
  let validationMatched=false,validationProven=false;
  try{const r=allCells.SpecialCells(-4174);if(r===null)validationProven=true;else if(r!==undefined&&r!=="")validationMatched=true;}
  catch(error){if(/^(?:No cells (?:were )?found[.!]?|未找到单元格[。！!]?|找不到单元格[。！!]?|没有找到单元格[。！!]?)$/i.test(String(error?.message||"").trim()))validationProven=true;}
  if(validationMatched||!validationProven)refuse("validation_present_or_unreadable");
  // Blank sheets can be referenced by formulas or workbook names. Conservatively
  // reject any substring of the target name in those native formulas.
  let formulaCells=0;
  for(const info of infos){
    if(info.name===target.name)continue;
    const other=sheets.Item(info.name),u=usedInfo(other);formulaCells+=u.rows*u.columns;
    for(const property of ["Shapes","QueryTables"])if(countCollection(other,property).count!==0)refuse("other_sheet_object_reference_unproven",{otherSheet:info.name,property});
    if(formulaCells>5000)refuse("workbook_formula_proof_budget_reached");
    const mm=matrix(u.range,"Formula",u.rows,u.columns);
    if(mm.some(r=>r.some(v=>typeof v==="string"&&(v.toLowerCase().includes(target.name.toLowerCase())||/^=/.test(v)&&(/(?:INDIRECT|EVALUATE)\s*\(/i.test(v)||/(?:'[^']+'|[\w.\u3400-\u9fff]+):(?:'[^']+'|[\w.\u3400-\u9fff]+)!|'[^']*:[^']*'!/.test(v))))))refuse("worksheet_referenced_or_dynamic_reference",{otherSheet:info.name});
  }
  const names=countCollection(book,"Names");if(names.count>100)refuse("workbook_name_proof_budget_reached");
  for(let i=1;i<=names.count;i++){guardBudget();const item=names.collection.Item(i),ref=get(item,"RefersTo");if(typeof ref!=="string"||!ref.trim())refuse("workbook_name_unreadable");if(ref.toLowerCase().includes(target.name.toLowerCase())||/(?:INDIRECT|EVALUATE)\s*\(/i.test(ref)||/:[^!]*!/.test(ref))refuse("worksheet_referenced_by_name");}
  guardBudget();
  // Never use legacy force from input. Only this proof may bypass the default
  // Sheet1 protection, and only within this same synchronous native command.
  if(typeof sheet.Delete!=="function")refuse("native_delete_unavailable");
  const alerts=get(app,"DisplayAlerts");
  if(typeof alerts!=="boolean"&&alerts!==0&&alerts!==-1&&alerts!==1)refuse("display_alert_state_unreadable");
  guardDocument();
  try{app.DisplayAlerts=false;const quiet=get(app,"DisplayAlerts");if(quiet!==false&&quiet!==0)refuse("display_alert_state_not_applied");sheet.Delete();}finally{app.DisplayAlerts=alerts;}
  const after=wpsConnectorWorksheetInfos(sheets).map(x=>x.name);
  const expected=before.filter(n=>n!==target.name);
  if(JSON.stringify(after)!==JSON.stringify(expected))wpsConnectorFail("BLANK_SHEET_DELETE_UNVERIFIED","Native deletion result could not be verified; do not replay.",{sheetName:target.name,possiblyApplied:true});
  return {host:"et",sheetName:target.name,deleted:true,blankVerified:true,proof:{usedRange:"A1",valuesAndFormulasEmpty:true,unmerged:true,objectCollectionsChecked:7,conditionalFormatsEmpty:true,dataValidationEmpty:true,otherFormulaCellsChecked:formulaCells,workbookNamesChecked:names.count},remainingWorksheetCount:after.length,worksheets:after};
}
function wpsConnectorEtDeleteWorksheet(input = {}) {
  if(input.confirmBlank===true)return wpsConnectorEtDeleteBlankDefaultSheet(input);
  const app = wpsConnectorApp();
  const sheets = wpsConnectorWorksheets();
  const sheet = wpsConnectorSheet({ sheetName: input.sheetName });
  const infos = wpsConnectorWorksheetInfos(sheets);
  const count = infos.length || Number(wpsConnectorMember(sheets, "Count") || 0);
  const targetName = String(wpsConnectorMember(sheet, "Name") || input.sheetName || "");
  const userSheets = infos.filter((item) => !item.system);
  if (!input.force && wpsConnectorIsProtectedWorksheetName(targetName)) {
    wpsConnectorFail("LAST_SHEET_DELETE_REFUSED", "Refusing to delete a protected worksheet.", { sheetName: targetName, sheetCount: count, userSheetCount: userSheets.length, worksheets: infos, forceSupported: true });
  }
  if (count <= 1 || (!wpsConnectorIsSystemWorksheetName(targetName) && userSheets.length <= 1)) {
    wpsConnectorFail("LAST_SHEET_DELETE_REFUSED", "Refusing to delete the last user worksheet.", { sheetName: targetName, sheetCount: count, userSheetCount: userSheets.length, worksheets: infos });
  }
  try { app.DisplayAlerts = false; } catch {}
  if (typeof sheet.Delete === "function") sheet.Delete();
  try { app.DisplayAlerts = true; } catch {}
  return { host: "et", sheetName: input.sheetName, deleted: true };
}
async function wpsConnectorEtReadRange(input = {}) {
  const { sheet, range, address } = wpsConnectorRange(input);
  const shape = wpsConnectorRangeShape(range);
  if (input.metadataOnly === true) return { host: "et", sheetName: String(wpsConnectorMember(sheet, "Name") || input.sheetName || ""), address, rowCount: shape.rowCount, columnCount: shape.columnCount, metadataOnly: true };
  wpsConnectorEtAssertReadLimit(shape, input);
  const valueReadStarted = Date.now();
  const values = await wpsConnectorEtReadValues(sheet, range, shape, input);
  const valueReadMs = Date.now() - valueReadStarted;
  const requestedDisplayText = input.includeDisplayText === true;
  const allowDisplayTextCellFallback = requestedDisplayText && wpsConnectorCanReadEtDisplayText(shape);
  const bulkDisplayText = requestedDisplayText ? wpsConnectorEtTryMatrix(wpsConnectorMember(range, "Text"), shape) : null;
  let displayTextMatrix = bulkDisplayText;
  if (requestedDisplayText && !displayTextMatrix) {
    const numberFormats = wpsConnectorEtReadPropertyMatrix(
      range,
      shape,
      ["NumberFormatLocal", "NumberFormat"],
      { fillScalar: true, cellFallback: allowDisplayTextCellFallback, emptyValue: "" },
      sheet,
    );
    if (numberFormats) {
      displayTextMatrix = allowDisplayTextCellFallback
        ? wpsConnectorEtRangeMatrix(range, shape, (cell, row, column) => wpsConnectorEtDisplayValue(
          values?.[row - 1]?.[column - 1],
          { numberFormat: numberFormats?.[row - 1]?.[column - 1] || "" },
          cell ? wpsConnectorMember(cell, "Text") : undefined,
        ), sheet)
        : values.map((row, rowIndex) => row.map((value, columnIndex) => wpsConnectorEtDisplayValue(
          value,
          { numberFormat: numberFormats?.[rowIndex]?.[columnIndex] || "" },
        )));
    }
  }
  const includeDisplayText = Array.isArray(displayTextMatrix);
  const result = { host: "et", sheetName: String(wpsConnectorMember(sheet, "Name") || input.sheetName || ""), address, values, text: includeDisplayText ? wpsConnectorPreviewValues(displayTextMatrix) : wpsConnectorPreviewValues(values) };
  result.textPreview = wpsConnectorPreviewMeta(includeDisplayText ? displayTextMatrix : values);
  if (includeDisplayText) result.displayText = displayTextMatrix;
  if (requestedDisplayText && !includeDisplayText) result.displayTextSkipped = true;
  const scanStarted = Date.now();
  let scanFormulas;
  try {
    if(shape.rowCount*shape.columnCount<=WPS_CONNECTOR_ET_ERROR_SCAN_CELL_LIMIT || input.includeFormulas)scanFormulas=wpsConnectorSafeGet(range,"Formula") || wpsConnectorSafeGet(range,"FormulaLocal");
    const errorScan = wpsConnectorEtScanFormulaErrors(range, shape, sheet, WPS_CONNECTOR_ET_ERROR_SCAN_CELL_LIMIT,{values,formulas:scanFormulas,...(requestedDisplayText?{bulkText:bulkDisplayText}:{})});
    result.formulaErrorScan = wpsConnectorEtFormulaErrorScanSummary(errorScan);
    result.formulaErrorCountIsLowerBound = !errorScan.complete;
    if (!errorScan.skipped) {
      result.formulaErrors = errorScan.errors;
      result.formulaErrorCount = errorScan.errors.length;
    }
  } catch (error) {
    result.formulaErrorWarning = error.message;
    result.formulaErrorScan = { skipped: true, complete: false, countIsLowerBound:true, reason: error.message };
    result.formulaErrorCountIsLowerBound = true;
  }
  result.readTiming = { valueReadMs, formulaErrorScanMs: Date.now() - scanStarted };
  if (input.includeFormulas) {
    try { result.formulas = scanFormulas ?? (wpsConnectorMember(range, "Formula") || wpsConnectorMember(range, "FormulaLocal")); } catch (error) { result.formulaWarning = error.message; }
  }
  if (input.includeFormats) {
    try {
      result.formats = wpsConnectorReadFormats(range, input.formatMode !== "profile", input.formatMode === "profile" ? { includeBorderItems: false } : {});
      const dimensions = input.formatMode === "profile"
        ? wpsConnectorEtReadDimensions(range, shape, {
          rowIndexes: [...new Set([1, Math.min(shape.rowCount, Number(input.formatProfileHeaderRows ?? 1) + 1), shape.rowCount])],
          columnIndexes: Array.from({ length: shape.columnCount }, (_, index) => index + 1),
        })
        : wpsConnectorEtReadDimensions(range, shape);
      if (input.formatMode === "profile") {
        result.formatSnapshot = {
          ...wpsConnectorEtReadFormatProfile(range, shape, values, { ...input, includeDisplayText }, sheet),
          rowHeights: dimensions.rowHeights,
          columnWidths: dimensions.columnWidths,
          columnWidthsSkipped: dimensions.columnWidthsSkipped || 0,
        };
        result.formatReadStrategy = "profile";
      } else if (input.includeCellFormats || input.includeDisplayText) {
        const cellFormats = input.includeCellFormats ? wpsConnectorEtRangeMatrix(range, shape, (cell) => cell ? wpsConnectorReadFormats(cell, false) : {}, sheet) : undefined;
        const displayText = includeDisplayText ? displayTextMatrix : undefined;
        result.formatSnapshot = { version: 2, rowCount: shape.rowCount, columnCount: shape.columnCount, cells: cellFormats, displayText, rowHeights: dimensions.rowHeights, columnWidths: dimensions.columnWidths, readStrategy: "full", exactFields: ["numberFormat", "fontName", "fontNameFarEast", "fontNameAscii", "fontSize", "bold", "fontColor", "fillColor", "horizontalAlignment", "verticalAlignment", "wrapText", "italic", "underline", "indentLevel", "leftIndent", "firstLineIndent", "rightIndent"], sampleCount: shape.rowCount * shape.columnCount };
        result.formatReadStrategy = "full";
      }
    } catch (error) { result.formatWarning = error.message; }
  }
  return result;
}
async function wpsConnectorEtReadUsedRange(input = {}) {
  const sheet = wpsConnectorSheet(input);
  const sheetName = String(wpsConnectorMember(sheet, "Name") || input.sheetName || "");
  let used;
  try { used = sheet.UsedRange; } catch (error) { used = null; }
  if (!used) wpsConnectorFail("ET_USED_RANGE_UNAVAILABLE", "当前工作表没有可读取的已用区域。", { sheetName });
  const address = String(wpsConnectorEtAddress(used) || "").replace(/\$/g, "");
  if (!address) wpsConnectorFail("ET_USED_RANGE_UNAVAILABLE", "无法读取当前工作表的已用区域地址。", { sheetName });
  const shape = wpsConnectorRangeShape(used);
  const result = await wpsConnectorEtReadRange({ ...input, sheetName, address });
  return { ...result, usedRange: { address, row: shape.row, column: shape.column, rowCount: shape.rowCount, columnCount: shape.columnCount } };
}
const WPS_CONNECTOR_ET_ERROR_TOKENS = new Set(["#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NULL!", "#NUM!", "#GETTING_DATA"]);
const WPS_CONNECTOR_ET_ERROR_SCAN_CELL_LIMIT = 2000;
// Native Range.Text may be scalar on WPS: each fallback cell crosses the host bridge.
// A bounded best-effort read must never block a normal value read for the full command timeout.
const WPS_CONNECTOR_ET_ERROR_SCAN_BUDGET_MS = 3000;
function wpsConnectorEtSheetProtection(sheet) {
  const value = wpsConnectorSafeGet(sheet, "ProtectContents");
  if (value === null || value === undefined || value === "") return null;
  return Boolean(Number(value) || value === true);
}
function wpsConnectorEtCountNonEmptyCells(range) {
  const raw = wpsConnectorMember(range, "Value2");
  const rawFormulas = wpsConnectorMember(range, "Formula") || wpsConnectorMember(range, "FormulaLocal");
  const values = raw === undefined || raw === null ? [] : wpsConnectorNormalizeValues(raw);
  const formulas = rawFormulas === undefined || rawFormulas === null ? [] : wpsConnectorNormalizeValues(rawFormulas);
  const rowCount = Math.max(values.length, formulas.length);
  let count = 0;
  for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
    const valueRow = Array.isArray(values[rowIndex]) ? values[rowIndex] : [values[rowIndex]];
    const formulaRow = Array.isArray(formulas[rowIndex]) ? formulas[rowIndex] : [formulas[rowIndex]];
    const columnCount = Math.max(valueRow.length, formulaRow.length);
    for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
      const value = valueRow[columnIndex];
      const formula = formulaRow[columnIndex];
      const hasValue = value !== null && value !== undefined && !(typeof value === "string" && value.trim() === "");
      const hasFormula = typeof formula === "string" && formula.trim().startsWith("=");
      if (hasValue || hasFormula) count += 1;
    }
  }
  return count;
}
// 公式错误可能在 Value2 上表现为 null。优先使用可证明尺寸完整的宿主 Text 矩阵。
// 对无批量 Text 的宿主限制逐格回退耗时；未检查的单元格必须标明，不得认作无错误。
function wpsConnectorEtFormulaErrorScanSummary(scan) {
  const { errors, ...summary } = scan;
  return { ...summary, countIsLowerBound: !scan.complete,
    coverageNote: scan.complete ? "All requested cells scanned." : "Partial scan: formulaErrorCount is a lower bound, not evidence that the unscanned cells are error-free." };
}
// Typed bulk formula/value evidence is sufficient for ordinary non-error results. Ambiguous
// null formula outputs and possible VT_ERROR numeric encodings still require native Text.
function wpsConnectorEtPossibleErrorNumber(value) {
  return typeof value==="number" && Number.isInteger(value) &&
    ((value>=2000&&value<=2047)||(value>=-2146828288&&value<=-2146826241)||(value>=2148139008&&value<=2148141055));
}
function wpsConnectorEtScanFormulaErrors(range, shape, worksheet = null, limit = WPS_CONNECTOR_ET_ERROR_SCAN_CELL_LIMIT, evidence = {}) {
  const started = Date.now(),cellCount=shape.rowCount*shape.columnCount;
  if(cellCount>limit)return {skipped:true,complete:false,reason:`cell count ${cellCount} exceeds the ${limit} cell formula error scan limit`,cellCount,limit,examined:0,unreadable:0,remaining:cellCount,errors:[]};
  const startRow=shape.row||Number(wpsConnectorMember(range,"Row"))||1,startColumn=shape.column||Number(wpsConnectorMember(range,"Column"))||1;
  const provided=k=>Object.prototype.hasOwnProperty.call(evidence,k);
  const matrix=provided("bulkText")?evidence.bulkText:wpsConnectorEtTryMatrix(wpsConnectorSafeGet(range,"Text"),shape);
  const values=wpsConnectorEtTryMatrix(provided("values")?evidence.values:wpsConnectorSafeGet(range,"Value2"),shape);
  const formulas=wpsConnectorEtTryMatrix(provided("formulas")?evidence.formulas:wpsConnectorSafeGet(range,"Formula"),shape);
  const formulaCensusKnown=!!formulas&&formulas.every(row=>row.every(x=>x===null||["string","boolean","number"].includes(typeof x)));
  let examined=0,unreadable=0,typedExamined=0,nativeTextExamined=0,bulkTextExamined=0,formulaCells=0,formulaCellsExamined=0,formulaCellsUnreadable=0,budgetExceeded=false;
  const errors=[],unknownAddresses=[];
  for(let row=1;row<=shape.rowCount;row++)for(let column=1;column<=shape.columnCount;column++){
    const address=wpsConnectorA1(startRow+row-1,startColumn+column-1);
    const formula=formulas?.[row-1]?.[column-1],value=values?.[row-1]?.[column-1],hasFormula=typeof formula==="string"&&formula.startsWith("=");
    if(hasFormula)formulaCells++;
    let raw=matrix?.[row-1]?.[column-1],method=typeof raw==="string"?"bulkText":null,cell=null;
    // Exact bulk matrix shape is mandatory. Plain typed values (and blanks with known
    // no formula) are not opaque formula errors. Null formula results remain ambiguous.
    if(!method&&values&&formulas&&formula!==undefined&&value!==undefined){
      if(typeof value==="string"&&value.trim()!==""||typeof value==="boolean"||typeof value==="number"&&Number.isFinite(value)&&!wpsConnectorEtPossibleErrorNumber(value)||!hasFormula&&(value===null||value==="")&&(formula===null||formula==="")){
        raw=value??"";method="typed";
      }
    }
    if(!method){
      if(Date.now()-started>=WPS_CONNECTOR_ET_ERROR_SCAN_BUDGET_MS){budgetExceeded=true;if(unknownAddresses.length<100)unknownAddresses.push(address);continue;}
      cell=wpsConnectorEtCellAt(range,row,column,worksheet,{startRow,startColumn});
      raw=cell?wpsConnectorSafeGet(cell,"Text"):null;method="nativeText";
    }
    examined++;if(method==="typed")typedExamined++;else if(method==="bulkText")bulkTextExamined++;else nativeTextExamined++;
    if(raw===null||raw===undefined||!["string","number","boolean"].includes(typeof raw)){
      unreadable++;if(hasFormula)formulaCellsUnreadable++;if(unknownAddresses.length<100)unknownAddresses.push(address);continue;
    }
    if(hasFormula)formulaCellsExamined++;
    const valueText=String(value??"").trim(),rawText=String(raw).trim();
    const token=WPS_CONNECTOR_ET_ERROR_TOKENS.has(valueText.toUpperCase())?valueText:WPS_CONNECTOR_ET_ERROR_TOKENS.has(rawText.toUpperCase())?rawText:null;
    if(token){
      // Error diagnostics alone may fetch the precise formula if bulk Formula is unavailable.
      if((typeof formula!=="string"||!formula)&&!cell&&Date.now()-started<WPS_CONNECTOR_ET_ERROR_SCAN_BUDGET_MS)cell=wpsConnectorEtCellAt(range,row,column,worksheet,{startRow,startColumn});
      errors.push({address,text:token,formula:typeof formula==="string"&&formula?formula:cell?String(wpsConnectorSafeGet(cell,"Formula")??wpsConnectorSafeGet(cell,"FormulaLocal")??""):""});
    }
  }
  const remaining=cellCount-examined,complete=remaining===0&&unreadable===0;
  return {skipped:false,complete,reason:budgetExceeded?"native Text scan time budget exceeded; only unproven cells need readback":unreadable?"some host formula/value results remain unproven":"",cellCount,limit,errors,examined,unreadable,remaining,typedExamined,nativeTextExamined,bulkTextExamined,formulaCells:formulaCensusKnown?formulaCells:null,formulaCellsExamined:formulaCensusKnown?formulaCellsExamined:null,formulaCellsUnreadable:formulaCensusKnown?formulaCellsUnreadable:null,formulaCoverageComplete:formulaCensusKnown?formulaCellsExamined===formulaCells:null,unprovenAddresses:unknownAddresses,elapsedMs:Date.now()-started,...(!complete?{partial:true}:{})};
}
function wpsConnectorEtOverwritePreview(prepared) {
  const targets = [];
  if (prepared.values || prepared.explicitFormulas) targets.push({ address: prepared.address, range: prepared.range });
  for (const item of prepared.formulaRanges || []) targets.push({ address: item.address, range: prepared.sheet.Range(item.address) });
  let nonEmptyCellCount = 0;
  const hitTargets = [];
  for (const target of targets) {
    const count = wpsConnectorEtCountNonEmptyCells(target.range);
    if (count > 0) {
      nonEmptyCellCount += count;
      hitTargets.push({ address: target.address, nonEmptyCellCount: count });
    }
  }
  return { willOverwrite: nonEmptyCellCount > 0, nonEmptyCellCount, targets: hitTargets };
}
function wpsConnectorEtAssertOverwriteAllowed(prepared, confirmed) {
  if (confirmed === true) return;
  const preview = wpsConnectorEtOverwritePreview(prepared);
  if (!preview.willOverwrite) return;
  wpsConnectorFail("TARGET_RANGE_NOT_EMPTY", `Target ranges contain non-empty cells (${preview.nonEmptyCellCount}). Set overwriteConfirmed=true to write.`, {
    address: prepared.address,
    requestedAddress: prepared.requestedAddress,
    sheetName: String(wpsConnectorCall(prepared.sheet.Name) || prepared.fallbackSheetName || ""),
    nonEmptyCellCount: preview.nonEmptyCellCount,
    targets: preview.targets,
  });
}
// 写后回读比对：宿主"成功"不等于写进去了（受保护表/只读区域会静默忽略）。
function wpsConnectorEtVerifyPreparedWrite(prepared) {
  const { sheet, range, address, values, explicitFormulas, formulaRanges, treatLeadingEqualsAsFormula } = prepared;
  const startRow = Number(wpsConnectorMember(range, "Row")) || 1;
  const startColumn = Number(wpsConnectorMember(range, "Column")) || 1;
  const derivedFormulas = values && treatLeadingEqualsAsFormula ? wpsConnectorLeadingEqualsToFormulas(values) : null;
  const needsFormulas = Boolean(explicitFormulas)
    || (Array.isArray(formulaRanges) && formulaRanges.length > 0)
    || Boolean(derivedFormulas);
  // 只读需要的矩阵：纯值写入不再额外读一次 Formula，公式写入不再额外读一次 Value2。
  const actualValues = values ? wpsConnectorNormalizeValues(wpsConnectorMember(range, "Value2")) : null;
  const actualFormulas = needsFormulas
    ? wpsConnectorNormalizeValues(wpsConnectorMember(range, "Formula") || wpsConnectorMember(range, "FormulaLocal"))
    : null;
  const diffs = [];
  const warnings = [];
  const pushDiff = (row, column, field, expected, actual) => {
    if (diffs.length >= 20) return;
    diffs.push({ address: wpsConnectorA1(row, column), field, expected, actual: actual ?? null });
  };
  let expectedCount = 0;
  let checkedCount = 0;
  if (values) {
    expectedCount += 1;
    checkedCount += 1;
    const expected = wpsConnectorNormalizeValues(values);
    for (let r = 0; r < expected.length; r += 1) {
      const row = Array.isArray(expected[r]) ? expected[r] : [expected[r]];
      for (let c = 0; c < row.length; c += 1) {
        const expectedFormula = explicitFormulas?.[r]?.[c] || (derivedFormulas && Array.isArray(derivedFormulas[r]) ? derivedFormulas[r][c] : "");
        const absoluteRow = startRow + r;
        const absoluteColumn = startColumn + c;
        // 以公式形式写入的单元格只能比公式文本：Value2 回读的是计算结果，不是写入串。
        if (typeof expectedFormula === "string" && expectedFormula.trim()) {
          const actualFormula = actualFormulas[r]?.[c] ?? "";
          if (wpsConnectorEtNormalizeFormulaText(expectedFormula) !== wpsConnectorEtNormalizeFormulaText(actualFormula)) {
            pushDiff(absoluteRow, absoluteColumn, "formulas", expectedFormula, actualFormula);
          }
          continue;
        }
        const actualValue = actualValues[r]?.[c] ?? null;
        const cellAddress = wpsConnectorA1(absoluteRow, absoluteColumn);
        const classification = wpsConnectorEtClassifyValueDiff(row[c], actualValue);
        if (classification === "mismatch") {
          pushDiff(absoluteRow, absoluteColumn, "values", row[c], actualValue);
        } else if (classification !== "match") {
          // 归一化等价/推断等价不是差异：记 warning，绝不能算 WRITE_NOT_APPLIED。
          if (warnings.length < 20) warnings.push(wpsConnectorEtVerificationWarning(classification, cellAddress, "values", row[c], actualValue));
        }
      }
    }
  }
  if (explicitFormulas) {
    expectedCount += 1;
    checkedCount += 1;
    diffs.push(...wpsConnectorEtCompareFormulaMatrix(explicitFormulas, actualFormulas, address).slice(0, Math.max(0, 20 - diffs.length)));
  }
  for (const item of formulaRanges || []) {
    expectedCount += 1;
    checkedCount += 1;
    const sub = sheet.Range(item.address);
    diffs.push(...wpsConnectorEtCompareFormulaMatrix(item.formulas, wpsConnectorMember(sub, "Formula") || wpsConnectorMember(sub, "FormulaLocal"), item.address).slice(0, Math.max(0, 20 - diffs.length)));
  }
  return {
    expectedCount,
    checkedCount,
    mismatchCount: diffs.length,
    diffs,
    warnings,
    truncated: diffs.length >= 20,
    sheetProtected: wpsConnectorEtSheetProtection(sheet),
  };
}
function wpsConnectorEtWriteFailure(prepared, verification, phase) {
  const sheetProtected = verification.sheetProtected === true;
  // 语义拆分：真"宿主静默忽略"（工作表保护，写入了但回读不到任何效果）与
  // "写入了但回读对不上"是两种故障。前者必须修权限，后者先核对 diffs（常见原因是
  // 以公式形式写入后回读的是计算结果而非公式文本）。applied 字段让调用方不必猜。
  return {
    code: sheetProtected ? "SHEET_PROTECTED" : "WRITE_NOT_APPLIED",
    phase,
    applied: sheetProtected ? "false" : "unknown",
    verificationOnly: !sheetProtected,
    message: sheetProtected
      ? "The worksheet is protected, so the host silently ignored the write; nothing was applied."
      : "The host accepted the write, but the read-back does not match what was requested. Check diffs: formula cells are compared as formula text, not computed values.",
    details: {
      address: prepared.address,
      requestedAddress: prepared.requestedAddress,
      sheetName: String(wpsConnectorCall(prepared.sheet.Name) || prepared.fallbackSheetName || ""),
      sheetProtected: verification.sheetProtected,
      expectedCount: verification.expectedCount,
      checkedCount: verification.checkedCount,
      mismatchCount: verification.mismatchCount,
      diffs: verification.diffs,
      truncated: verification.truncated,
    },
  };
}
function wpsConnectorEtAssertWriteApplied(prepared, verification) {
  if (verification.mismatchCount === 0) return;
  const failure = wpsConnectorEtWriteFailure(prepared, verification, "write");
  wpsConnectorFail(failure.code, failure.message, failure.details);
}
function wpsConnectorEtPrepareWrite(input = {}) {
  const { sheet, range: requestedRange, address: requestedAddress } = wpsConnectorRange(input);
  const values = input.values !== undefined ? wpsConnectorRequireMatrix(input.values, "values") : null;
  const explicitFormulas = input.formulas !== undefined ? wpsConnectorRequireMatrix(input.formulas, "formulas") : null;
  const numberFormats = input.numberFormats != null ? wpsConnectorRequireMatrix(input.numberFormats, "numberFormats") : null;
  // P0-2 forceText：强制按文本写入。与 numberFormats 语义冲突（一个要求宿主不转换、
  // 一个指定数字格式），两者同时提供时直接拒绝，不猜调用方意图。
  const forceText = input.forceText === true;
  if (forceText && numberFormats) {
    wpsConnectorFail("INVALID_ARGUMENT", "forceText 与 numberFormats 语义冲突：forceText 要求宿主不做数值/日期转换，不能同时指定数字格式。请二选一。", { field: "numberFormats" });
  }
  const formulaRanges = Array.isArray(input.formulaRanges)
    ? input.formulaRanges.map((item) => ({
        address: wpsConnectorValidateAddress(item?.address, "formulaRanges[].address"),
        formulas: wpsConnectorRequireMatrix(item.formulas, "formulaRanges[].formulas"),
      }))
    : [];
  // 尺寸以"真正会被写入的那个矩阵"为准：values 在就按 values，否则按显式 formulas。
  const sizingMatrix = values || explicitFormulas;
  // 地址是 A1 单格、矩阵是 13×8 时，WPS 只写左上角一格并返回成功。
  // 这里先把区域对齐到矩阵尺寸（矩阵比区域大则报错、不写），写到哪片区域一并回给调用方。
  const fitted = sizingMatrix
    ? wpsConnectorRangeForMatrix(sheet, requestedRange, sizingMatrix, values ? "values" : "formulas")
    : { range: requestedRange, address: "", resized: false };
  const range = fitted.range;
  const address = fitted.address || requestedAddress;
  // 所有尺寸校验都放在第一次写入之前：任何一块矩阵超出它声明的区域都在这里抛出，
  // 不会出现"值已经写进去、后面的格式/公式矩阵才报错"的半成品。
  if (values && explicitFormulas) wpsConnectorRangeForMatrix(sheet, range, explicitFormulas, "formulas");
  // 数字格式走的是整块属性赋值：矩阵比区域小，WPS 会把一个格式铺满整个区域（或丢行），
  // 所以这里要求与写入区域完全同尺寸，而不是"不超出就行"。
  if (numberFormats) wpsConnectorRequireSameMatrixSize(range, numberFormats, "numberFormats");
  for (const item of formulaRanges) {
    wpsConnectorRangeForMatrix(sheet, sheet.Range(item.address), item.formulas, "formulaRanges[].formulas");
  }
  const prepared = {
    sheet,
    range,
    address,
    requestedAddress,
    fallbackSheetName: input.sheetName,
    addressResized: fitted.resized,
    values,
    explicitFormulas,
    numberFormats,
    formulaRanges,
    treatLeadingEqualsAsFormula: input.treatLeadingEqualsAsFormula === true,
    // P0-3 文本保真默认开启：字符串值默认按文本写入（宿主不得做日期/数字推断）。
    // 逃生舱：显式 forceText:false 恢复宿主推断；显式 numberFormats 对命中单元格优先于默认文本格式。
    textPreserveStrings: input.forceText !== false,
    forceText,
    skipOverwriteCheck: input.skipOverwriteCheck === true,
  };
  // 覆盖确认：目标区域已有内容时必须显式确认，否则这一块 0 写（语义对齐 Office 侧）。
  // write_blocks 在同一次同步调用里已经做过整批覆盖预检，跳过第二次重复扫描。
  if (!prepared.skipOverwriteCheck) wpsConnectorEtAssertOverwriteAllowed(prepared, input.overwriteConfirmed === true);
  return prepared;
}
// P0-2/P0-3 forceText 支撑：找出"会被宿主静默转换的文本单元格"在矩阵里的位置。
// 只挑非空字符串且不是派生公式的格子：数字/布尔/null 保持宿主默认推断；
// 以 "=" 开头的串在 treatLeadingEqualsAsFormula=true 时按公式写入，不能套 "@"。
// numberFormats 显式覆盖到的单元格不套 "@"：调用方的数字格式优先于默认文本保真。
function wpsConnectorEtForceTextCells(values, treatLeadingEqualsAsFormula, numberFormats) {
  const normalized = wpsConnectorNormalizeValues(values);
  const formatMatrix = numberFormats != null ? wpsConnectorNormalizeValues(numberFormats) : null;
  const cells = [];
  let nonEmptyCount = 0;
  let onlyStrings = true;
  for (let r = 0; r < normalized.length; r += 1) {
    const row = Array.isArray(normalized[r]) ? normalized[r] : [normalized[r]];
    for (let c = 0; c < row.length; c += 1) {
      const value = row[c];
      if (value === null || value === undefined || value === "") continue;
      nonEmptyCount += 1;
      if (typeof value !== "string") { onlyStrings = false; continue; }
      if (treatLeadingEqualsAsFormula && value.trimStart().startsWith("=")) continue;
      if (formatMatrix) {
        const formatRow = Array.isArray(formatMatrix[r]) ? formatMatrix[r] : [formatMatrix[r]];
        const formatValue = formatRow[c];
        if (formatValue !== null && formatValue !== undefined && String(formatValue).trim() !== "") continue;
      }
      cells.push({ row: r + 1, column: c + 1 });
    }
  }
  return { normalized, cells, nonEmptyCount };
}
function wpsConnectorEtApplyForceTextFormat(prepared) {
  const { sheet, range, values, treatLeadingEqualsAsFormula, numberFormats, explicitFormulas } = prepared;
  const { cells: candidates, nonEmptyCount } = wpsConnectorEtForceTextCells(values, treatLeadingEqualsAsFormula, numberFormats);
  const cells=candidates.filter(c=>!explicitFormulas?.[c.row-1]?.[c.column-1]);
  if (!cells.length) return 0;
  // 两种属性都能设为文本格式：优先 NumberFormatLocal，宿主不支持时回退 NumberFormat；
  // 两者都失败说明 forceText 在这个宿主上无法兑现，必须显式报错而不是假装成功。
  const setTextFormat = (target) => {
    try { target.NumberFormatLocal = "@"; return true; } catch {}
    try { target.NumberFormat = "@"; return true; } catch {}
    return false;
  };
  const refuse = () => wpsConnectorFail("FORCE_TEXT_UNSUPPORTED", "宿主不支持把写入区域设置为文本格式（\"@\"），forceText 无法保证文本不被静默转换。", { address: prepared.address, requestedAddress: prepared.requestedAddress });
  // 快速路径：只有当"每个非空单元格都是合格的文本单元格"（没有被跳过的公式格等）
  // 才整段设一次 "@"；否则逐格设置，避免把 "@" 套到公式格上导致公式被当成文本写入。
  if (cells.length === nonEmptyCount && !explicitFormulas?.some(row=>row.some(Boolean))) {
    if (!setTextFormat(range)) refuse();
    return cells.length;
  }
  const startRow = Number(wpsConnectorMember(range, "Row")) || 1;
  const startColumn = Number(wpsConnectorMember(range, "Column")) || 1;
  for (const cell of cells) {
    let cellRange = null;
    try { cellRange = sheet.Range(wpsConnectorA1(startRow + cell.row - 1, startColumn + cell.column - 1)); } catch {}
    if (!cellRange || !setTextFormat(cellRange)) refuse();
  }
  return cells.length;
}
// RC4: WPS COM can silently ignore a 2D NumberFormatLocal assignment, especially after Formula assignment.
// Native scalar ranges with identical format are much cheaper and preserve sparse holes exactly.
function wpsConnectorEtApplyIncrementalNumberFormats(prepared, formulaOnly=false) {
  const matrix=prepared.numberFormats;if(!matrix)return false;
  const engine=globalThis.ConnectorIncremental;
  const fm=formulaOnly?matrix.map((row,r)=>row.map((f,c)=>prepared.explicitFormulas?.[r]?.[c]?f:null)):matrix;
  const startRow=Number(wpsConnectorMember(prepared.range,"Row"))||1,startColumn=Number(wpsConnectorMember(prepared.range,"Column"))||1;
  let count=0;
  for(const x of engine.formatRectangles(fm)){
    const first=wpsConnectorA1(startRow+x.r,startColumn+x.c), last=wpsConnectorA1(startRow+x.r+x.rows-1,startColumn+x.c+x.cols-1);
    const target=prepared.sheet.Range(first===last?first:first+":"+last);
    try{target.NumberFormatLocal=x.value;}catch(error){try{target.NumberFormat=x.value;}catch{throw error;}}
    count++;
  }
  return count>0;
}
function wpsConnectorEtApplyPreparedWrite(prepared) {
  const { sheet, range, address, requestedAddress, values, explicitFormulas, numberFormats, formulaRanges, treatLeadingEqualsAsFormula } = prepared;
  let formulasApplied = false;
  let numberFormatsApplied = false;
  let textCellsFormatted = 0;
  // numberFormats 必须先于默认文本保真应用：文本保真只对 numberFormats 未覆盖的
  // 字符串单元格补 "@"，两者不会互相覆盖（显式 forceText 与 numberFormats 冲突仍在预检拒绝）。
  if (numberFormats) {
    // numberFormats 与写入区域同尺寸（上面已校验），不会再触发 WPS 的"同一格式铺满"或"丢行"。
    numberFormatsApplied = prepared.incremental?wpsConnectorEtApplyIncrementalNumberFormats(prepared):wpsConnectorSetMatrixProperty(range, "NumberFormatLocal", numberFormats);
  }
  if (values && (prepared.forceText === true || prepared.textPreserveStrings === true)) {
    textCellsFormatted = wpsConnectorEtApplyForceTextFormat(prepared);
  }
  if (values) range.Value2 = wpsConnectorNormalizeValues(values);
  const formulas = explicitFormulas || (treatLeadingEqualsAsFormula && values ? wpsConnectorLeadingEqualsToFormulas(values) : null);
  if (formulas) formulasApplied = wpsConnectorApplyFormulaMatrix(sheet, range, formulas);
  if(prepared.incremental&&numberFormats&&explicitFormulas)wpsConnectorEtApplyIncrementalNumberFormats(prepared,true);
  for (const item of formulaRanges) {
    if (wpsConnectorApplyFormulaMatrix(sheet, sheet.Range(item.address), item.formulas)) formulasApplied = true;
  }
  const shape = wpsConnectorRangeShape(range, values || formulas || [[null]]);
  return {
    host: "et",
    sheetName: String(wpsConnectorCall(sheet.Name) || prepared.fallbackSheetName || ""),
    address,
    requestedAddress,
    addressResized: prepared.addressResized === true,
    rowCount: shape.rowCount,
    columnCount: shape.columnCount,
    formulasApplied,
    numberFormatsApplied,
    forceText: prepared.forceText === true || textCellsFormatted > 0,
  };
}
function wpsConnectorEtWriteRange(input = {}) {
  const prepared = wpsConnectorEtPrepareWrite(input);
  const output = wpsConnectorEtApplyPreparedWrite(prepared);
  let verification;
  try {
    verification = wpsConnectorEtVerifyPreparedWrite(prepared);
  } catch (error) {
    // 回读本身失败（宿主读 Value2/Formula 抛错）时不能声称已验证，但也不能吞掉既有的写入结果语义
    // （例如 formula 应用失败时的 formulasApplied=false），因此不抛异常，而是显式标记未验证。
    return {
      ...output,
      verified: false,
      verification: { status: "unverified", ok: false, reason: error?.message || String(error), expectedCount: 0, checkedCount: 0, mismatchCount: 0, diffs: [], truncated: false },
    };
  }
  wpsConnectorEtAssertWriteApplied(prepared, verification);
  const passed = verification.warnings.length === 0;
  return {
    ...output,
    verified: true,
    verification: {
      status: passed ? "passed" : "passed_with_warnings",
      ok: true,
      expectedCount: verification.expectedCount,
      checkedCount: verification.checkedCount,
      mismatchCount: 0,
      diffs: [],
      warnings: verification.warnings,
      truncated: false,
    },
  };
}
function wpsConnectorColorValue(value) {
  const text = String(value || "").replace("#", "");
  if (!/^[0-9a-fA-F]{6}$/.test(text)) return value;
  const r = parseInt(text.slice(0, 2), 16);
  const g = parseInt(text.slice(2, 4), 16);
  const b = parseInt(text.slice(4, 6), 16);
  return r + g * 256 + b * 65536;
}
// 水平 / 垂直对齐在 WPS 里是两套常量：垂直的 top(-4160) 恰好等于水平的 left(-4131) 之外的另一个值，
// 早先垂直复用水平映射，top/bottom 查不到就被静默跳过（调用方却看到 applied 里有它或没有它）。
const WPS_CONNECTOR_ET_HORIZONTAL_ALIGNMENT = { left: -4131, center: -4108, centre: -4108, right: -4152, justify: -4130, distributed: -4117 };
const WPS_CONNECTOR_ET_VERTICAL_ALIGNMENT = { top: -4160, center: -4108, centre: -4108, middle: -4108, bottom: -4107 };
function wpsConnectorAlignment(value, field = "horizontalAlignment") {
  if (value === undefined || value === null || String(value).trim() === "") return undefined;
  const map = field === "verticalAlignment" ? WPS_CONNECTOR_ET_VERTICAL_ALIGNMENT : WPS_CONNECTOR_ET_HORIZONTAL_ALIGNMENT;
  const text = String(value).trim().toLowerCase();
  const mapped = map[text];
  // 拼错或传了别的宿主的词（如 "middle" 给水平）必须报错：静默跳过等于调用方以为已经设上了。
  if (mapped === undefined) {
    wpsConnectorFail("INVALID_ARGUMENT", `${field} 不支持 "${value}"。可用值：${[...new Set(Object.keys(map))].join(" / ")}。`, {
      field, value, allowed: [...new Set(Object.keys(map))],
    });
  }
  return mapped;
}
function wpsConnectorEtFormatRange(input = {}, control=null) {
  const { sheet, range, address } = wpsConnectorRange(input);
  const applied = [];
  if (input.fontName) { if(control?.fontPreflightVerified!==true)wpsConnectorEtRequireNativeFontName(range,sheet,address,input.fontName); range.Font.Name = input.fontName; }
  if (input.fontSize) { range.Font.Size = input.fontSize; applied.push("fontSize"); }
  if (typeof input.bold === "boolean") { range.Font.Bold = input.bold ? -1 : 0; applied.push("bold"); }
  if (typeof input.italic === "boolean" && wpsConnectorSafeSet(range.Font, "Italic", input.italic ? -1 : 0)) applied.push("italic");
  if (input.underline !== undefined && wpsConnectorSafeSet(range.Font, "Underline", input.underline === true ? 1 : input.underline)) applied.push("underline");
  if (input.fontColor) { range.Font.Color = wpsConnectorColorValue(input.fontColor); applied.push("fontColor"); }
  if (input.fillColor) { range.Interior.Color = wpsConnectorColorValue(input.fillColor); applied.push("fillColor"); }
  if (input.numberFormat) { range.NumberFormatLocal = input.numberFormat; applied.push("numberFormat"); }
  const hAlign = wpsConnectorAlignment(input.horizontalAlignment, "horizontalAlignment");
  if (hAlign !== undefined) { range.HorizontalAlignment = hAlign; applied.push("horizontalAlignment"); }
  const vAlign = wpsConnectorAlignment(input.verticalAlignment, "verticalAlignment");
  if (vAlign !== undefined) { range.VerticalAlignment = vAlign; applied.push("verticalAlignment"); }
  if (typeof input.wrapText === "boolean") { range.WrapText = input.wrapText; applied.push("wrapText"); }
  for (const [field, property] of [["indentLevel", "IndentLevel"], ["leftIndent", "LeftIndent"], ["firstLineIndent", "FirstLineIndent"], ["rightIndent", "RightIndent"]]) {
    if (input[field] !== undefined && wpsConnectorSafeSet(range, property, input[field])) applied.push(field);
  }
  if (input.rowHeight) { range.RowHeight = input.rowHeight; applied.push("rowHeight"); }
  if (input.columnWidth) { range.ColumnWidth = input.columnWidth; applied.push("columnWidth"); }
  if (input.border) { range.Borders.LineStyle = 1; if (input.borderColor) range.Borders.Color = wpsConnectorColorValue(input.borderColor); applied.push("border"); }
  if (input.autofit) {
    try { range.Columns.AutoFit(); applied.push("autofitColumns"); } catch {}
    try { range.Rows.AutoFit(); applied.push("autofitRows"); } catch {}
  }
  let fontVerification; if(input.fontName){fontVerification=wpsConnectorEtVerifyNativeFontName(range,sheet,address,input.fontName);applied.push("fontName");}
  return { host: "et", sheetName: String(wpsConnectorCall(sheet.Name) || input.sheetName || ""), address, formatted: true, applied, ...(fontVerification?{fontVerification}:{}) };
}
// et.format_range_batch 的扁平字段白名单：与 et.format_range 使用的字段一致。
const WPS_CONNECTOR_ET_FORMAT_FIELDS = ["fontName", "fontSize", "bold", "italic", "underline", "fontColor", "fillColor", "numberFormat", "horizontalAlignment", "verticalAlignment", "wrapText", "indentLevel", "leftIndent", "firstLineIndent", "rightIndent", "rowHeight", "columnWidth", "border", "borderColor", "autofit"];
const WPS_CONNECTOR_ET_FORMAT_ITEM_KEYS = ["sheetName", "address", "sessionId", "verifyFormats"];
// P0-1 配套归一化：把顶层 input.sheetName / input.verifyFormats 下发给缺少自身值的 item。
// item 自身显式值优先；其余字段原样保留。
function wpsConnectorEtNormalizeFormatItems(input = {}, items) {
  const topSheetName = input.sheetName;
  const topVerifyFormats = input.verifyFormats;
  return items.map((item) => {
    if (!item || typeof item !== "object" || Array.isArray(item)) return item;
    const normalized = { ...item };
    if (topSheetName !== undefined && (normalized.sheetName === undefined || normalized.sheetName === null || normalized.sheetName === "")) {
      normalized.sheetName = topSheetName;
    }
    if (topVerifyFormats !== undefined && normalized.verifyFormats === undefined) {
      normalized.verifyFormats = topVerifyFormats;
    }
    return normalized;
  });
}
// 批量格式：一次工具调用里连续格式化多个区域。整批先预检（字段 / 地址 / 工作表存在），
// 任一项预检失败则整批 0 应用；界面仍是一个 item 一个 item 应用（宿主只有单区域接口），
// 但只占用一次 tool 往返，避免调用方为标题 / 表头 / 数据区 / 列宽连发七八条 et.format_range。
function wpsConnectorEtFormatRangeBatch(input = {}) {
  const started = Date.now();
  const items = Array.isArray(input.items) ? input.items : [];
  if (!items.length) wpsConnectorFail("INVALID_ARGUMENT", "items 至少包含一个格式项。", { field: "items" });
  const normalizedItems = wpsConnectorEtNormalizeFormatItems(input, items);
  const preparedItems = [];
  const results = [];
  for (const [index, item] of normalizedItems.entries()) {
    const result = { index, address: item?.address || "", sheetName: item?.sheetName || input.sheetName || "", ok: false };
    results.push(result);
    try {
      if (!item || typeof item !== "object" || Array.isArray(item)) {
        wpsConnectorFail("INVALID_ARGUMENT", "items[] 必须是对象。", { field: "items[]", index });
      }
      const unknownKeys = Object.keys(item).filter((key) => !WPS_CONNECTOR_ET_FORMAT_ITEM_KEYS.includes(key) && !WPS_CONNECTOR_ET_FORMAT_FIELDS.includes(key));
      if (unknownKeys.length) {
        wpsConnectorFail("INVALID_ARGUMENT", `items[${index}] 含未知字段：${unknownKeys.join(", ")}。可使用格式字段：${WPS_CONNECTOR_ET_FORMAT_FIELDS.join(", ")}。`, { field: "items[]", index, unknownFields: unknownKeys, allowedFields: WPS_CONNECTOR_ET_FORMAT_FIELDS });
      }
      const address = wpsConnectorValidateAddress(item.address, "items[].address");
      const sheetName = String(item.sheetName || input.sheetName || "");
      const format = {};
      for (const key of WPS_CONNECTOR_ET_FORMAT_FIELDS) if (item[key] !== undefined) format[key] = item[key];
      if (Object.keys(format).length === 0) {
        wpsConnectorFail("INVALID_ARGUMENT", `items[${index}] 没有格式字段，至少提供一个（如 bold / fillColor / numberFormat）。`, { field: "items[]", index });
      }
      wpsConnectorAlignment(format.horizontalAlignment, "horizontalAlignment");
      wpsConnectorAlignment(format.verticalAlignment, "verticalAlignment");
      const sheet=wpsConnectorSheet({ sheetName });
      if(format.fontName)wpsConnectorEtRequireNativeFontName(sheet.Range(address),sheet,address,format.fontName);
      preparedItems.push({ index, sheetName, address, format, result, verifyFormats: item.verifyFormats === true });
    } catch (error) {
      result.error = wpsConnectorErrorDetails(error, `item:${index}`);
    }
  }
  if (preparedItems.length !== items.length) {
    for (const result of results) {
      if (result.error) continue;
      result.skipped = true;
      result.error = { code: "BATCH_PREFLIGHT_FAILED", phase: `item:${result.index}`, message: "Format batch preflight failed; no item was formatted.", details: {} };
    }
    return { host: "et", itemCount: items.length, okCount: 0, failedCount: results.length, preflightFailed: true, results, timings: { totalMs: Date.now() - started } };
  }
  for (const prepared of preparedItems) {
    try {
      const formatted = wpsConnectorEtFormatRange({ ...prepared.format, sheetName: prepared.sheetName, address: prepared.address },{fontPreflightVerified:!!prepared.format.fontName});
      prepared.result.ok = true;
      prepared.result.applied = formatted.applied;
      if(formatted.fontVerification)prepared.result.fontVerification=formatted.fontVerification;
      if (!prepared.result.sheetName) prepared.result.sheetName = formatted.sheetName;
      // P1-3：应用成功后才做格式回读验证；验证失败不改变 ok（应用与应用验证是两件事）。
      if (prepared.verifyFormats) wpsConnectorEtFormatVerifyItem(prepared);
    } catch (error) {
      prepared.result.error = wpsConnectorErrorDetails(error, `item:${prepared.index}`);
    }
  }
  const okCount = results.filter((item) => item.ok).length;
  const output = { host: "et", itemCount: items.length, okCount, failedCount: items.length - okCount, results, timings: { totalMs: Date.now() - started } };
  if (input.verifyFormats === true) output.verifyFormats = true;
  return output;
}
// P1-3：format_range_batch 的格式回读验证。可验证字段逐一比对；无法可靠回读的字段
// 只列入 formatUnverifiedFields，绝不声称已验证。验证信息独立于应用结果：
// formatVerified=false 时 item.ok 仍可能为 true（应用成功、验证发现偏差）。
const WPS_CONNECTOR_ET_FORMAT_VERIFIABLE_FIELDS = ["fontName", "fontSize", "bold", "italic", "fillColor", "fontColor", "numberFormat", "horizontalAlignment", "verticalAlignment", "wrapText"];
const WPS_CONNECTOR_ET_FORMAT_UNVERIFIABLE_FIELDS = ["underline", "indentLevel", "leftIndent", "firstLineIndent", "rightIndent", "rowHeight", "columnWidth", "border", "borderColor", "autofit"];
function wpsConnectorEtFormatVerifyOne(field, expected, readback, range) {
  switch (field) {
    case "fontName":
      return String(expected).trim().toLowerCase() === String(readback?.fontName ?? "").trim().toLowerCase();
    case "fontSize": {
      const actual = Number(readback?.fontSize);
      return Number.isFinite(actual) && Math.abs(actual - Number(expected)) < 0.01;
    }
    case "bold":
    case "italic":
    case "wrapText":
      return wpsConnectorFormatBoolean(readback?.[field]) === Boolean(expected);
    case "fillColor":
    case "fontColor":
      return Number(readback?.[field]) === Number(wpsConnectorColorValue(expected));
    case "numberFormat": {
      const expectedText = String(expected).trim().toLowerCase();
      // NumberFormatLocal 与 NumberFormat 任一回读值与请求一致即算一致（宿主可能只暴露其中一种）。
      if (String(readback?.numberFormat ?? "").trim().toLowerCase() === expectedText) return true;
      let alternate = "";
      try { alternate = String(wpsConnectorSafeGet(range, "NumberFormat") ?? ""); } catch {}
      return alternate.trim().toLowerCase() === expectedText;
    }
    case "horizontalAlignment":
    case "verticalAlignment":
      return Number(readback?.[field]) === wpsConnectorAlignment(expected, field);
  }
  return undefined;
}
function wpsConnectorEtFormatVerifyItem(prepared) {
  const { result } = prepared;
  result.formatMismatch = [];
  result.formatUnverifiedFields = [];
  try {
    const sheet = wpsConnectorSheet({ sheetName: prepared.sheetName });
    const range = sheet.Range(prepared.address);
    const readback = wpsConnectorReadFormats(range, false);
    const applied = new Set(result.applied || []);
    let verifiedAll = true;
    for (const field of WPS_CONNECTOR_ET_FORMAT_VERIFIABLE_FIELDS) {
      if (!(field in prepared.format)) continue;
      if (!applied.has(field)) continue; // 被宿主/安全层跳过未应用的可验证字段，不谎报已验证
      const outcome = field==="fontName"&&result.fontVerification?.ok===true?true:wpsConnectorEtFormatVerifyOne(field, prepared.format[field], readback, range);
      if (outcome === undefined) {
        result.formatUnverifiedFields.push(field);
        verifiedAll = false;
        continue;
      }
      if (outcome === false) {
        result.formatMismatch.push({ field, expected: prepared.format[field], actual: readback?.[field] ?? null });
        verifiedAll = false;
      }
    }
    // 无法可靠回读的字段：请求过就列入 unverified，不参与 verified 判定。
    for (const field of WPS_CONNECTOR_ET_FORMAT_UNVERIFIABLE_FIELDS) {
      if (field in prepared.format) result.formatUnverifiedFields.push(field);
    }
    result.formatVerified = verifiedAll;
  } catch (error) {
    // 回读本身抛错：不能声称已验证，也不能把它算成应用失败。
    result.formatVerified = false;
    result.formatMismatch = [];
    result.formatVerifyError = error?.message || String(error);
  }
}
const WPS_CONNECTOR_ET_MERGED_SCAN_DEFAULT_LIMIT = 50000;
const WPS_CONNECTOR_ET_MERGED_SCAN_MAX_LIMIT = 200000;
const WPS_CONNECTOR_ET_MERGE_DROPPED_CELL_LIMIT = 200;
function wpsConnectorEtMergedScanLimit(input = {}) {
  const requested = Number(input.maxCells);
  const limit = Number.isFinite(requested) && requested > 0 ? Math.floor(requested) : WPS_CONNECTOR_ET_MERGED_SCAN_DEFAULT_LIMIT;
  return Math.max(1, Math.min(WPS_CONNECTOR_ET_MERGED_SCAN_MAX_LIMIT, limit));
}
function wpsConnectorEtReadMergeArea(cell) {
  let area = null;
  try { area = wpsConnectorMember(cell, "MergeArea"); } catch { return { readable: false, area: null }; }
  if (!area) return { readable: false, area: null };
  let row;
  let column;
  let rowCount;
  let columnCount;
  try {
    row = Number(wpsConnectorMember(area, "Row"));
    column = Number(wpsConnectorMember(area, "Column"));
    rowCount = Number(wpsConnectorMember(wpsConnectorMember(area, "Rows"), "Count"));
    columnCount = Number(wpsConnectorMember(wpsConnectorMember(area, "Columns"), "Count"));
  } catch {
    return { readable: false, area: null };
  }
  if (![row, column, rowCount, columnCount].every((value) => Number.isFinite(value) && value >= 1)) {
    return { readable: false, area: null };
  }
  if (rowCount === 1 && columnCount === 1) return { readable: true, area: null };
  return {
    readable: true,
    area: {
      row,
      column,
      rowCount,
      columnCount,
      address: `${wpsConnectorA1(row, column)}:${wpsConnectorA1(row + rowCount - 1, column + columnCount - 1)}`,
    },
  };
}
function wpsConnectorEtCellFormatSnapshot(cell) {
  const font = wpsConnectorSafeGet(cell, "Font");
  const interior = wpsConnectorSafeGet(cell, "Interior");
  return {
    numberFormat: wpsConnectorSafeGet(cell, "NumberFormat"),
    horizontalAlignment: wpsConnectorSafeGet(cell, "HorizontalAlignment"),
    verticalAlignment: wpsConnectorSafeGet(cell, "VerticalAlignment"),
    wrapText: wpsConnectorSafeGet(cell, "WrapText"),
    fontName: font ? wpsConnectorSafeGet(font, "Name") : null,
    fontSize: font ? wpsConnectorSafeGet(font, "Size") : null,
    bold: font ? wpsConnectorSafeGet(font, "Bold") : null,
    fontColor: font ? wpsConnectorSafeGet(font, "Color") : null,
    fillColor: interior ? wpsConnectorSafeGet(interior, "Color") : null,
  };
}
function wpsConnectorEtFormatSnapshotDiffs(before, after, ignoredKeys = []) {
  const ignored = new Set(ignoredKeys);
  const diffs = [];
  for (const key of Object.keys(before || {})) {
    if (ignored.has(key)) continue;
    const left = before[key];
    const right = after?.[key];
    if (left === null || left === undefined) continue;
    if (left !== right) diffs.push({ field: key, before: left, after: right ?? null });
  }
  return diffs;
}
function wpsConnectorEtValueEquivalent(left, right) {
  const empty = (value) => value === null || value === undefined || value === "";
  if (empty(left) && empty(right)) return true;
  if (left instanceof Date || right instanceof Date) {
    if (left instanceof Date && right instanceof Date) return left.getTime() === right.getTime();
    return false;
  }
  if (typeof left === "number" && typeof right === "number") {
    if (Number.isNaN(left) && Number.isNaN(right)) return true;
    return Math.abs(left - right) < 1e-12;
  }
  return left === right;
}
function wpsConnectorEtScanMergedCells(range, input = {}) {
  const shape = wpsConnectorRangeShape(range);
  const cellTotal = Math.max(0, shape.rowCount * shape.columnCount);
  const limit = Math.min(cellTotal || 1, wpsConnectorEtMergedScanLimit(input));
  const scanAddress = String(wpsConnectorEtAddress(range) || input.address || "").replace(/\$/g, "");
  const mergedCells = [];
  const seen = new Set();
  const warnings = [];
  const scanRect = { startRow: shape.row, startColumn: shape.column, endRow: shape.row + shape.rowCount - 1, endColumn: shape.column + shape.columnCount - 1 };
  const partialMergedCells = [];
  let scanned = 0;
  let readable = 0;
  let cellReadFailures = 0;
  let truncated = false;
  for (let rowOffset = 1; rowOffset <= shape.rowCount; rowOffset += 1) {
    for (let columnOffset = 1; columnOffset <= shape.columnCount; columnOffset += 1) {
      if (scanned >= limit) { truncated = true; break; }
      scanned += 1;
      let cell = null;
      try { cell = range.Cells.Item(rowOffset, columnOffset); } catch { cell = null; }
      if (!cell) { cellReadFailures += 1; truncated = true; continue; }
      const probe = wpsConnectorEtReadMergeArea(cell);
      if (probe.readable) readable += 1;
      if (!probe.area) continue;
      const key = `${probe.area.row}:${probe.area.column}`;
      if (seen.has(key)) continue;
      seen.add(key);
      const mergedCell = {
        address: probe.area.address,
        startRow: probe.area.row,
        startColumn: probe.area.column,
        endRow: probe.area.row + probe.area.rowCount - 1,
        endColumn: probe.area.column + probe.area.columnCount - 1,
        rowCount: probe.area.rowCount,
        columnCount: probe.area.columnCount,
      };
      mergedCells.push(mergedCell);
      if (mergedCell.startRow < scanRect.startRow || mergedCell.startColumn < scanRect.startColumn || mergedCell.endRow > scanRect.endRow || mergedCell.endColumn > scanRect.endColumn) partialMergedCells.push(mergedCell);
    }
    if (truncated) break;
  }
  if (scanned > 0 && readable === 0) {
    wpsConnectorFail("HOST_UNSUPPORTED", "当前 WPS 版本无法读取 Range.MergeArea，不能确认合并单元格状态。", { address: scanAddress });
  }
  if (cellReadFailures > 0) warnings.push(`有 ${cellReadFailures} 个单元格无法读取，合并区域扫描可能不完整。`);
  if (truncated) warnings.push(`扫描达到上限（已扫描 ${scanned} / ${cellTotal} 个单元格），结果可能不完整；可用 address 缩小范围或提高 maxCells。`);
  mergedCells.sort((a, b) => (a.startRow - b.startRow) || (a.startColumn - b.startColumn));
  return {
    mergedCells,
    partialMergedCells,
    partialCount: partialMergedCells.length,
    complete: !truncated,
    truncated,
    scan: { address: scanAddress, rowCount: shape.rowCount, columnCount: shape.columnCount, cellCount: cellTotal, scannedCellCount: scanned, limit },
    warnings,
  };
}
function wpsConnectorEtReadMergedCells(input = {}) {
  const sheet = wpsConnectorSheet(input);
  const sheetName = String(wpsConnectorMember(sheet, "Name") || input.sheetName || "");
  let address = input.address ? wpsConnectorValidateAddress(input.address, "address") : "";
  let range = null;
  if (address) {
    range = sheet.Range(address);
    if (!range) wpsConnectorFail("INVALID_ADDRESS", `Range not found: ${address}`, { address, sheetName });
  } else {
    try { range = sheet.UsedRange; } catch { range = null; }
    if (!range) wpsConnectorFail("ET_USED_RANGE_UNAVAILABLE", "当前工作表没有可读取的已用区域。", { sheetName });
    address = String(wpsConnectorEtAddress(range) || "").replace(/\$/g, "");
    if (!address) wpsConnectorFail("ET_USED_RANGE_UNAVAILABLE", "无法读取当前工作表的已用区域地址。", { sheetName });
  }
  const shape = wpsConnectorRangeShape(range);
  const scan = wpsConnectorEtScanMergedCells(range, { ...input, address });
  const result = {
    host: "et",
    sheetName,
    address,
    indexBase: 1,
    mergedCells: scan.mergedCells,
    count: scan.mergedCells.length,
    mergedCount: scan.mergedCells.length,
    partial: scan.partialCount > 0,
    partialCount: scan.partialCount,
    partialMergedCells: scan.partialMergedCells,
    complete: scan.complete,
    truncated: scan.truncated,
    verified: scan.complete,
    readMethod: "Range.MergeArea",
    scan: scan.scan,
    warnings: scan.warnings,
  };
  if (!input.address) {
    result.usedRange = { address, row: shape.row, column: shape.column, rowCount: shape.rowCount, columnCount: shape.columnCount };
  }
  return result;
}
function wpsConnectorEtMergeVerified(input={},merge){
  const core=globalThis.ConnectorIncremental,plan=core.verifiedMergePlan(input),sheet=wpsConnectorSheet(input);
  const fail=(code,message,possiblyApplied=false)=>wpsConnectorFail(code,message,{sheetName:plan.sheetName,address:plan.address,possiblyApplied});
  if(String(wpsConnectorMember(sheet,"Name"))!==plan.sheetName||wpsConnectorIsSystemWorksheetName(plan.sheetName))fail("MERGE_TARGET_MISMATCH","Exact ordinary worksheet identity required.");
  const checkedRange=(address,box)=>{const range=sheet.Range(address);if(!range||Number(wpsConnectorMember(range,"Row"))!==box.r1||Number(wpsConnectorMember(range,"Column"))!==box.c1||Number(wpsConnectorMember(wpsConnectorMember(range,"Rows"),"Count"))!==box.r2-box.r1+1||Number(wpsConnectorMember(wpsConnectorMember(range,"Columns"),"Count"))!==box.c2-box.c1+1)throw Error("Native exact range geometry unavailable.");return range;};
  const snapshot=after=>{
    const halo=checkedRange(plan.haloAddress,plan.halo),shape={row:plan.halo.r1,column:plan.halo.c1,rowCount:plan.halo.r2-plan.halo.r1+1,columnCount:plan.halo.c2-plan.halo.c1+1};
    const values=wpsConnectorEtTryMatrix(wpsConnectorMember(halo,"Value2"),shape),formulas=wpsConnectorEtTryMatrix(wpsConnectorMember(halo,"Formula"),shape);
    const areas=new Set(),observed=[];const started=Date.now();
    for(let r=1;r<=shape.rowCount;r++)for(let c=1;c<=shape.columnCount;c++){
      if(Date.now()-started>3000)throw Error("Native merge proof budget exceeded.");
      const cell=wpsConnectorEtCellAt(halo,r,c,sheet,{startRow:shape.row,startColumn:shape.column}),area=cell&&wpsConnectorMember(cell,"MergeArea");
      if(!area)throw Error("Native MergeArea unavailable for each requested/control cell.");
      const rr=Number(wpsConnectorMember(area,"Row")),cc=Number(wpsConnectorMember(area,"Column")),nr=Number(wpsConnectorMember(wpsConnectorMember(area,"Rows"),"Count")),nc=Number(wpsConnectorMember(wpsConnectorMember(area,"Columns"),"Count"));
      if(![rr,cc,nr,nc].every(n=>Number.isInteger(n)&&n>=1)||rr>shape.row+r-1||cc>shape.column+c-1||rr+nr-1<shape.row+r-1||cc+nc-1<shape.column+c-1)throw Error("Native MergeArea geometry does not contain probed cell.");
      const key=nr*nc>1?wpsConnectorA1(rr,cc)+":"+wpsConnectorA1(rr+nr-1,cc+nc-1):null;
      if(key)areas.add(key);
      observed.push({r:shape.row+r-1,c:shape.column+c-1,key,rr,cc,nr,nc});
    }
    for(const source of observed.filter(x=>x.key))for(const cell of observed)if(cell.r>=source.rr&&cell.r<source.rr+source.nr&&cell.c>=source.cc&&cell.c<source.cc+source.nc&&cell.key!==source.key)throw Error("Conflicting native MergeArea geometry across constituent cells.");
    return {geometry:core.verifiedMergeGeometry(plan,[...areas],merge,after),content:core.verifiedMergeContents(plan,values,formulas)};
  };
  let range,before;
  try{range=checkedRange(plan.address,plan.target);if(typeof range[merge?"Merge":"UnMerge"]!=="function")throw Error("Native operation unavailable.");before=snapshot(false);}catch(e){fail(e.code||"MERGE_PREFLIGHT_UNAVAILABLE",String(e.message||e)+" No write.");}
  if(before.geometry.exact===merge)return {host:"et",sheetName:plan.sheetName,address:plan.address,merged:merge,changed:false,blocksOk:true,verification:{ok:true,status:"passed",exactGeometry:true,contentsPreserved:true,neighborControlsPreserved:true}};
  try{
    if(merge)range.Merge(false);else range.UnMerge();
    const after=snapshot(true);
    if(JSON.stringify(before.content)!==JSON.stringify(after.content)||JSON.stringify(before.geometry.outside)!==JSON.stringify(after.geometry.outside))throw Error("Native content, formula, or neighboring merge geometry changed.");
    return {host:"et",sheetName:plan.sheetName,address:plan.address,merged:merge,changed:true,blocksOk:true,verification:{ok:true,status:"passed",exactGeometry:true,contentsPreserved:true,neighborControlsPreserved:true}};
  }catch(e){fail("MERGE_UNVERIFIED","Native outcome not verified; inspect before retry: "+String(e.message||e),true);}
}
function wpsConnectorEtMergeCells(input = {}) {
  const { sheet, range, address } = wpsConnectorRange(input);
  const sheetName = String(wpsConnectorMember(sheet, "Name") || input.sheetName || "");
  const shape = wpsConnectorRangeShape(range);
  if (shape.cellCount < 2) {
    wpsConnectorFail("INVALID_ARGUMENT", "merge_cells requires a range with at least 2 cells.", { address, sheetName, rowCount: shape.rowCount, columnCount: shape.columnCount });
  }
  if (typeof range.Merge !== "function") {
    wpsConnectorFail("HOST_UNSUPPORTED", "当前 WPS 版本不支持 Range.Merge，无法合并单元格。", { address, sheetName });
  }
  const center = input.center === true;
  const targetRect = { startRow: shape.row, startColumn: shape.column, endRow: shape.row + shape.rowCount - 1, endColumn: shape.column + shape.columnCount - 1 };
  const beforeScan = wpsConnectorEtScanMergedCells(range, { ...input, maxCells: Math.max(shape.cellCount, 1) });
  const overlapping = beforeScan.mergedCells.filter((region) => (
    region.startRow <= targetRect.endRow && region.endRow >= targetRect.startRow
    && region.startColumn <= targetRect.endColumn && region.endColumn >= targetRect.startColumn
  ));
  const exactBefore = overlapping.length === 1
    && overlapping[0].startRow === targetRect.startRow && overlapping[0].startColumn === targetRect.startColumn
    && overlapping[0].endRow === targetRect.endRow && overlapping[0].endColumn === targetRect.endColumn;
  if (overlapping.length && !exactBefore) {
    wpsConnectorFail("MERGE_OVERLAP", `Requested range ${address} partially overlaps an existing merged region; no merge was attempted.`, { address, sheetName, target: targetRect, overlapping });
  }
  if (exactBefore) {
    const warnings = beforeScan.warnings ? [...beforeScan.warnings] : [];
    let centered = false;
    if (center) {
      try {
        range.HorizontalAlignment = -4108;
        const alignment = wpsConnectorSafeGet(range, "HorizontalAlignment");
        centered = Number(alignment) === -4108;
      } catch (error) {
        warnings.push(`设置合并后居中失败：${error?.message || String(error)}`);
      }
      if (!centered) warnings.push("已请求合并后居中，但回读 HorizontalAlignment 未确认为居中。");
    }
    return {
      host: "et", sheetName, address, indexBase: 1,
      merged: true, alreadyMerged: true, changed: false, verified: beforeScan.complete && (!center || centered),
      centered,
      region: { address, row: shape.row, column: shape.column, rowCount: shape.rowCount, columnCount: shape.columnCount },
      mergedCells: beforeScan.mergedCells, count: beforeScan.mergedCells.length, mergedCount: beforeScan.mergedCells.length,
      complete: beforeScan.complete, truncated: beforeScan.truncated,
      droppedCells: [], droppedCount: 0, droppedCellsTruncated: false,
      readMethod: "Range.MergeArea", warnings,
    };
  }
  const values = (() => { try { return wpsConnectorNormalizeValues(wpsConnectorMember(range, "Value2")); } catch { return []; } })();
  const formulas = (() => {
    try { return wpsConnectorNormalizeValues(wpsConnectorMember(range, "Formula") || wpsConnectorMember(range, "FormulaLocal")); } catch { return []; }
  })();
  const topLeftBeforeCell = (() => { try { return range.Cells.Item(1, 1); } catch { return null; } })();
  const topLeftBefore = {
    value: values?.[0]?.[0] ?? null,
    formula: formulas?.[0]?.[0] ?? null,
  };
  const formatBefore = wpsConnectorEtCellFormatSnapshot(topLeftBeforeCell);
  const droppedCells = [];
  for (let r = 0; r < shape.rowCount; r += 1) {
    for (let c = 0; c < shape.columnCount; c += 1) {
      if (r === 0 && c === 0) continue;
      const value = values?.[r]?.[c] ?? null;
      const formula = formulas?.[r]?.[c] ?? null;
      const hasFormula = typeof formula === "string" && formula !== "";
      const hasValue = value !== null && value !== undefined && value !== "";
      if (hasValue || hasFormula) {
        droppedCells.push({ address: wpsConnectorA1(shape.row + r, shape.column + c), value, formula: hasFormula ? formula : null });
      }
    }
  }
  try {
    range.Merge(false);
  } catch (error) {
    wpsConnectorFail("MERGE_FAILED", `WPS Spreadsheet failed to merge ${address}.`, { address, sheetName, hostMessage: error?.message || String(error) });
  }
  const readbackRange = sheet.Range(address);
  const warnings = [];
  let centered = false;
  if (center) {
    try {
      readbackRange.HorizontalAlignment = -4108;
      const alignment = wpsConnectorSafeGet(readbackRange, "HorizontalAlignment");
      centered = Number(alignment) === -4108;
      if (!centered) warnings.push("已请求合并后居中，但回读 HorizontalAlignment 未确认为居中。");
    } catch (error) {
      warnings.push(`设置合并后居中失败：${error?.message || String(error)}`);
    }
  }
  const scan = wpsConnectorEtScanMergedCells(readbackRange, { maxCells: Math.max(shape.cellCount, 1) });
  const actual = scan.mergedCells;
  const regionMatches = actual.length === 1
    && actual[0].startRow === shape.row
    && actual[0].startColumn === shape.column
    && actual[0].rowCount === shape.rowCount
    && actual[0].columnCount === shape.columnCount;
  const readTopLeft = (() => {
    try {
      const cell = readbackRange.Cells.Item(1, 1);
      const formula = (() => { try { return wpsConnectorMember(cell, "Formula"); } catch { return null; } })();
      return { value: cell.Value2 ?? null, formula: formula ?? null, cell };
    } catch {
      return { value: null, formula: null, cell: null };
    }
  })();
  const topLeftAfter = { value: readTopLeft.value, formula: readTopLeft.formula };
  const topLeftPreserved = wpsConnectorEtValueEquivalent(topLeftBefore.value, topLeftAfter.value)
    && wpsConnectorEtValueEquivalent(topLeftBefore.formula, topLeftAfter.formula);
  const formatAfter = wpsConnectorEtCellFormatSnapshot(readTopLeft.cell);
  const formatDiffs = wpsConnectorEtFormatSnapshotDiffs(formatBefore, formatAfter, center ? ["horizontalAlignment"] : []);
  if (droppedCells.length) warnings.push(`合并清除了 ${droppedCells.length} 个非左上角单元格的值/公式，详见 droppedCells。`);
  if (!regionMatches) warnings.push("原生回读未确认请求区域恰好为一个合并区域。");
  if (!topLeftPreserved) warnings.push("原生回读发现左上角值或公式与合并前不一致。");
  if (formatDiffs.length) warnings.push("原生回读发现左上角部分格式与合并前不一致，详见 formatDiffs。");
  if (scan.warnings?.length) warnings.push(...scan.warnings);
  const verified = regionMatches && topLeftPreserved && formatDiffs.length === 0 && (!center || centered);
  return {
    host: "et",
    sheetName,
    address,
    indexBase: 1,
    merged: regionMatches,
    verified,
    centered: center ? centered : false,
    region: { address, row: shape.row, column: shape.column, rowCount: shape.rowCount, columnCount: shape.columnCount },
    mergedCells: actual,
    count: actual.length,
    mergedCount: actual.length,
    complete: scan.complete,
    truncated: scan.truncated,
    topLeftBefore,
    topLeftAfter,
    topLeftPreserved,
    formatPreserved: formatDiffs.length === 0,
    formatDiffs,
    droppedCells: droppedCells.slice(0, WPS_CONNECTOR_ET_MERGE_DROPPED_CELL_LIMIT),
    droppedCount: droppedCells.length,
    droppedCellsTruncated: droppedCells.length > WPS_CONNECTOR_ET_MERGE_DROPPED_CELL_LIMIT,
    warnings,
  };
}
function wpsConnectorEtUnmergeCells(input = {}) {
  const { sheet, range, address } = wpsConnectorRange(input);
  const sheetName = String(wpsConnectorMember(sheet, "Name") || input.sheetName || "");
  if (typeof range.UnMerge !== "function") {
    wpsConnectorFail("HOST_UNSUPPORTED", "当前 WPS 版本不支持 Range.UnMerge，无法取消合并。", { address, sheetName });
  }
  const beforeScan = wpsConnectorEtScanMergedCells(range, input);
  const before = beforeScan.mergedCells;
  const warnings = [];
  const shape = wpsConnectorRangeShape(range);
  const targetRect = { startRow: shape.row, startColumn: shape.column, endRow: shape.row + shape.rowCount - 1, endColumn: shape.column + shape.columnCount - 1 };
  const partial = before.filter((region) => !(
    region.startRow >= targetRect.startRow && region.endRow <= targetRect.endRow
    && region.startColumn >= targetRect.startColumn && region.endColumn <= targetRect.endColumn
  ));
  if (partial.length) {
    wpsConnectorFail("UNMERGE_PARTIAL_REGION", `Requested range ${address} cuts through an existing merged region; specify the full merged region.`, { address, sheetName, target: targetRect, partial });
  }
  if (!beforeScan.complete) warnings.push("取消合并前扫描不完整，以下 unmergedCells 可能未覆盖全部合并区域。");
  if (!before.length) {
    return {
      host: "et",
      sheetName,
      address,
      indexBase: 1,
      unmerged: false,
      changed: false,
      alreadyUnmerged: true,
      verified: beforeScan.complete,
      unmergedCount: 0,
      unmergedCells: [],
      remainingMergedCells: [],
      complete: beforeScan.complete,
      truncated: beforeScan.truncated,
      warnings,
    };
  }
  try {
    range.UnMerge();
  } catch (error) {
    wpsConnectorFail("UNMERGE_FAILED", `WPS Spreadsheet failed to unmerge ${address}.`, { address, sheetName, hostMessage: error?.message || String(error) });
  }
  const readbackRange = sheet.Range(address);
  const afterScan = wpsConnectorEtScanMergedCells(readbackRange, input);
  if (!afterScan.complete) warnings.push("取消合并后扫描不完整，无法确认剩余合并区域。");
  if (afterScan.warnings?.length) warnings.push(...afterScan.warnings);
  const verified = afterScan.complete && afterScan.mergedCells.length === 0;
  if (!verified) warnings.push("原生回读仍发现合并区域或扫描不完整，不能确认请求范围已全部取消合并。");
  return {
    host: "et",
    sheetName,
    address,
    indexBase: 1,
    unmerged: true,
    changed: true,
    verified,
    unmergedCount: before.length,
    unmergedCells: before,
    remainingMergedCells: afterScan.mergedCells,
    remainingMergedCount: afterScan.mergedCells.length,
    complete: afterScan.complete,
    truncated: afterScan.truncated || beforeScan.truncated,
    warnings,
  };
}
function wpsConnectorGetPathValue(object, path) {
  return String(path || "").split(".").reduce((current, key) => (current && Object.prototype.hasOwnProperty.call(current, key) ? current[key] : undefined), object);
}
function wpsConnectorSetPathValue(object, path, value) {
  const parts = String(path || "").split(".").filter(Boolean);
  if (!parts.length) return object;
  let cursor = object;
  for (let i = 0; i < parts.length - 1; i += 1) {
    const key = parts[i];
    if (!cursor[key] || typeof cursor[key] !== "object") cursor[key] = {};
    cursor = cursor[key];
  }
  cursor[parts[parts.length - 1]] = value;
  return object;
}
function wpsConnectorPickFields(object, fields) {
  if (!Array.isArray(fields) || !fields.length) return object;
  const out = {};
  for (const field of fields) {
    const value = wpsConnectorGetPathValue(object, field);
    if (value !== undefined) wpsConnectorSetPathValue(out, field, value);
  }
  return out;
}
function wpsConnectorEtReadFormatSample(input = {}) {
  const sheet = wpsConnectorSheet(input);
  const cells = Array.isArray(input.cells) && input.cells.length ? input.cells : [{ address: input.address }];
  const fields = input.fields || [];
  const results = [];
  for (const item of cells) {
    const address = typeof item === "string" ? item : item.address;
    const safeAddress = wpsConnectorValidateAddress(address, "cells[].address");
    const range = sheet.Range(safeAddress);
    const raw = wpsConnectorReadFormats(range, false);
    // The generic value may not be available even when script-specific values are.
    let genericName;try{genericName=wpsConnectorEtMemberPath(range,"Font.Name");}catch{}
    if(wpsConnectorEtConcreteFontName(genericName))raw.fontName=genericName;else delete raw.fontName;
    const fallbackFields=[];
    const cell = wpsConnectorEtCellAt(range,1,1,sheet);
    if(cell){
      const paths={bold:"Font.Bold",fontColor:"Font.Color",fillColor:"Interior.Color",fontName:"Font.Name",fontSize:"Font.Size",horizontalAlignment:"HorizontalAlignment",verticalAlignment:"VerticalAlignment",wrapText:"WrapText"};
      for(const [key,path] of Object.entries(paths))if(raw[key]===undefined){
        for(const candidate of [path]){
          try {let v=wpsConnectorEtMemberPath(cell,candidate);if(key==="bold"||key==="wrapText")v=wpsConnectorFormatBoolean(v);if(v!==undefined&&v!==null&&v!==""&&Number(v)!==9999999){raw[key]=v;fallbackFields.push(key);break;}}catch{}
        }
      }
    }
    const format = wpsConnectorPickFields(raw, fields);
    results.push({ address: safeAddress, format, ...(fallbackFields.length?{sampledTopLeftFields:fallbackFields}:{}), ...(fields.length?{missingFields:fields.filter(f=>wpsConnectorGetPathValue(format,f)===undefined)}:{}) });
  }
  return { host: "et", sheetName: String(wpsConnectorCall(sheet.Name) || input.sheetName || ""), count: results.length, fields, cells: results };
}
function wpsConnectorEtVerifyRange(input = {}) {
  const { sheet, range, address } = wpsConnectorRange(input);
  const values = wpsConnectorNormalizeValues(wpsConnectorMember(range, "Value2"));
  const formulas = wpsConnectorNormalizeValues(wpsConnectorMember(range, "Formula"));
  const shape = wpsConnectorRangeShape(range, values);
  const errors = [];
  const errorValues = new Set(["#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NULL!", "#NUM!"]);
  for (let r = 0; r < values.length; r += 1) {
    const row = Array.isArray(values[r]) ? values[r] : [values[r]];
    for (let c = 0; c < row.length; c += 1) {
      const text = String(row[c] ?? "");
      if (errorValues.has(text.toUpperCase())) errors.push({ address: wpsConnectorA1(shape.row + r, shape.column + c), value: text, formula: formulas[r]?.[c] });
    }
  }
  // Value2 为 null 的错误单元格只能靠逐格宿主 Text 发现，否则 verify 会把错误当通过。
  let formulaErrorScan = null;
  try {
    const scan = wpsConnectorEtScanFormulaErrors(range, shape, sheet, WPS_CONNECTOR_ET_ERROR_SCAN_CELL_LIMIT,{values,formulas});
    formulaErrorScan = wpsConnectorEtFormulaErrorScanSummary(scan);
    if (!scan.skipped) {
      for (const item of scan.errors) {
        if (errors.some((existing) => existing.address === item.address)) continue;
        errors.push({ address: item.address, value: item.text, formula: item.formula });
      }
    }
  } catch (error) { formulaErrorScan = { skipped: true, complete: false, reason: error.message }; }
  const checks = { formulaErrors: formulaErrorScan?.complete === true && errors.length === 0 };
  // 只匹配错误串不足以核对写入：给了期望值/期望公式就逐格比对。
  const expectedValues = input.expectedValues !== undefined ? wpsConnectorRequireMatrix(input.expectedValues, "expectedValues") : null;
  const expectedFormulas = input.expectedFormulas !== undefined ? wpsConnectorRequireMatrix(input.expectedFormulas, "expectedFormulas") : null;
  const valueDiffs = expectedValues ? wpsConnectorEtCompareValueMatrix(expectedValues, values, "values", address) : [];
  const formulaDiffs = expectedFormulas ? wpsConnectorEtCompareFormulaMatrix(expectedFormulas, formulas, address) : [];
  if (expectedValues) checks.values = valueDiffs.length === 0;
  if (expectedFormulas) checks.formulas = formulaDiffs.length === 0;
  return {
    host: "et",
    sheetName: String(wpsConnectorCall(sheet.Name) || input.sheetName || ""),
    address,
    ok: checks.formulaErrors && valueDiffs.length === 0 && formulaDiffs.length === 0,
    checks,
    formulaErrorCount: errors.length,
    formulaErrorCountIsLowerBound: formulaErrorScan?.complete !== true,
    formulaErrors: errors,
    formulaErrorScan,
    valueMismatchCount: valueDiffs.length,
    valueMismatches: valueDiffs,
    formulaMismatchCount: formulaDiffs.length,
    formulaMismatches: formulaDiffs,
    truncated: valueDiffs.length >= 20 || formulaDiffs.length >= 20,
  };
}
function wpsConnectorEtClearRange(input = {}) {
  const { range, address } = wpsConnectorRange(input);
  const applyTo = String(input.applyTo || "contents").toLowerCase();
  if (applyTo === "all" && typeof range.Clear === "function") range.Clear();
  else if (applyTo === "formats" && typeof range.ClearFormats === "function") range.ClearFormats();
  else if (typeof range.ClearContents === "function") range.ClearContents();
  else range.Value2 = "";
  return { host: "et", address, cleared: applyTo };
}
function wpsConnectorEtInsertColumnsVerified(input={}){return wpsConnectorEtVerifiedStructural(input,false);}
function wpsConnectorEtRenameWorksheetVerified(input={}){return wpsConnectorEtVerifiedStructural(input,true);}
function wpsConnectorEtVerifiedStructural(input,rename){
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=rename?core.verifiedRenameWorksheetPlan(input):core.verifiedInsertColumnPlan(input),app=wpsConnectorApp(),book=app.ActiveWorkbook;
  const fail=(reason,details={})=>wpsConnectorFail("STRUCTURE_PREFLIGHT_REFUSED","Cannot prove bounded native whole-workbook structural operation safety; nothing written.",{reason,possiblyApplied:false,...details});
  const guard=()=>{if(input.__wpsConnectorTarget?.documentKey&&wpsConnectorScope().documentKey!==input.__wpsConnectorTarget.documentKey)fail("document_identity_changed");};
  const count=(owner,name)=>{const collection=wpsConnectorMember(owner,name),n=wpsConnectorMember(collection,"Count");if(!collection||!Number.isInteger(n)||n<0)fail("native_collection_unreadable",{property:name});return n;};
  const snapshot=(preflight)=>{
    const sheets=wpsConnectorWorksheets(),n=wpsConnectorMember(sheets,"Count"),infos=wpsConnectorWorksheetInfos(sheets);
    if(!Number.isInteger(n)||n<1||n>12||infos.length!==n||infos.some(x=>!x.name||x.system)||new Set(infos.map(x=>x.name)).size!==n)fail("worksheet_inventory_unavailable");
    if(preflight&&(!book||count(book,"Names")!==0))fail("workbook_defined_names_present_or_unreadable");
    let total=0;const entries=[];
    for(const info of infos){
      if(preflight&&Date.now()-began>20000)fail("native_preflight_budget_reached");
      guard();const sheet=sheets.Item(info.name),used=wpsConnectorMember(sheet,"UsedRange");
      const row=wpsConnectorMember(used,"Row"),column=wpsConnectorMember(used,"Column"),nr=wpsConnectorMember(wpsConnectorMember(used,"Rows"),"Count"),nc=wpsConnectorMember(wpsConnectorMember(used,"Columns"),"Count");
      if(![row,column,nr,nc].every(x=>Number.isInteger(x)&&x>=1)||total+nr*nc>10000)fail("native_used_range_budget_or_shape",{sheetName:info.name});
      total+=nr*nc;if(preflight){
        if(!rename&&info.name===plan.sheetName&&column+nc-1+plan.count>16384)fail("used_range_right_edge_overflow");
        const merge=wpsConnectorMember(used,"MergeCells");if(merge!==false&&merge!==0)fail("merged_cells_present_or_unreadable",{sheetName:info.name});
        for(const prop of ["Shapes","Comments","Hyperlinks","ListObjects","PivotTables","QueryTables","Names"])if(count(sheet,prop)!==0)fail("complex_sheet_objects_present",{sheetName:info.name,property:prop});
        const all=wpsConnectorMember(sheet,"Cells");if(!all||count(all,"FormatConditions")!==0||typeof all.SpecialCells!=="function")fail("conditional_or_validation_proof_unavailable",{sheetName:info.name});
        let noValidation=false;
        try{noValidation=all.SpecialCells(-4174)===null;}catch(e){noValidation=/^(?:No cells (?:were )?found[.!]?|未找到单元格[。！!]?|找不到单元格[。！!]?|没有找到单元格[。！!]?)$/i.test(String(e?.message||"").trim());}
        if(!noValidation)fail("data_validation_present_or_unreadable",{sheetName:info.name});
      }
      const v=wpsConnectorMember(used,"Value2"),f=wpsConnectorMember(used,"Formula");
      if(v===undefined||f===undefined)fail("native_value_formula_unavailable",{sheetName:info.name});
      const shape={rowCount:nr,columnCount:nc},values=wpsConnectorEtTryMatrix(v,shape),formulas=wpsConnectorEtTryMatrix(f,shape);
      if(!values||!formulas)fail("native_matrix_incomplete",{sheetName:info.name});
      entries.push({name:info.name,row,column,values,formulas});
    }return entries;
  };
  guard();const before=snapshot(true),expected=core.verifiedStructuralContent(before,plan);
  if(Date.now()-began>20000)fail("native_preflight_budget_reached");
  const sheet=wpsConnectorSheet(plan);if(wpsConnectorMember(sheet,"Name")!==plan.sheetName)fail("target_identity_changed");
  let range=null;
  if(!rename){range=sheet.Range(plan.range);
  if(!range||typeof range.Insert!=="function")fail("native_entire_column_insert_unavailable");
  const width=wpsConnectorMember(wpsConnectorMember(range,"Columns"),"Count"),height=wpsConnectorMember(wpsConnectorMember(range,"Rows"),"Count");
  if(width!==plan.count||height!==1048576)fail("native_full_column_bounds_unproven",{width,height});}
  guard();
  try{
    if(rename)sheet.Name=plan.renameTo;else range.Insert(-4161); // one native structural call; never manual formula updates.
    const after=core.verifiedStructuralContent(snapshot(false)),verification=core.verifiedStructuralCompare(expected,after);
    return {host:"et",sheetName:plan.sheetName,...(rename?{oldName:plan.sheetName,newName:plan.renameTo}:{column:plan.column,count:plan.count}),status:verification.ok?"completed":"stopped",blocksOk:verification.ok,verification:{...verification,contentsAndCrossSheetFormulaReferences:verification.ok,fullStyleAndExternalDependencyCoverage:false,scope:"boundedSimpleWorkbook"},timings:{totalMs:Date.now()-began},...(!verification.ok?{failure:{code:"STRUCTURE_INSERT_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};
  }catch(error){return {host:"et",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"STRUCTURE_INSERT_UNVERIFIED",message:error.message,possiblyApplied:true,replay:false},timings:{totalMs:Date.now()-began}};}
}
function wpsConnectorEtInsertRange(input = {}) {
  const { range, address } = wpsConnectorRange(input);
  const shift = String(input.shift || "Down").toLowerCase() === "right" ? -4161 : -4121;
  if (typeof range.Insert === "function") range.Insert(shift);
  return { host: "et", address, inserted: true, shift: input.shift || "Down" };
}
function wpsConnectorEtDeleteRange(input = {}) {
  const { range, address } = wpsConnectorRange(input);
  const shift = String(input.shift || "Up").toLowerCase() === "left" ? -4159 : -4162;
  if (typeof range.Delete === "function") range.Delete(shift);
  return { host: "et", address, deleted: true, shift: input.shift || "Up" };
}
function wpsConnectorEtOutlineBounds(input = {}, item = {}) {
  const startRow = Number(item.startRow ?? input.startRow);
  const endRow = Number(item.endRow ?? input.endRow);
  if (!Number.isInteger(startRow) || !Number.isInteger(endRow) || startRow < 1 || endRow < startRow || endRow > 1048576) {
    wpsConnectorFail("INVALID_ARGUMENT", "startRow and endRow must be valid Spreadsheet row numbers.", { startRow, endRow, maxRow: 1048576 });
  }
  return { startRow, endRow, rowCount: endRow - startRow + 1, address: `${startRow}:${endRow}` };
}
function wpsConnectorEtOutlineRange(sheet, bounds) {
  // Never treat a non-callable Rows collection as a bounded range: on some WPS
  // builds that value represents every row in the worksheet.
  const attempts = [];
  if (typeof sheet?.Rows === "function") attempts.push(() => sheet.Rows(bounds.address));
  if (typeof sheet?.Range === "function") attempts.push(() => sheet.Range(bounds.address));
  for (const attempt of attempts) {
    try {
      const range = attempt();
      if (range) return range;
    } catch {}
  }
  wpsConnectorFail("OUTLINE_UNSUPPORTED", "WPS Spreadsheet does not expose a row range for outline operations.", { address: bounds.address, sheetName: String(wpsConnectorMember(sheet, "Name") || "") });
}
function wpsConnectorEtOutlineTargets(range) {
  return [range, wpsConnectorMember(range, "Rows"), wpsConnectorMember(range, "EntireRow")].filter((item, index, all) => item && all.indexOf(item) === index);
}
function wpsConnectorEtInvokeOutline(range, method) {
  for (const target of wpsConnectorEtOutlineTargets(range)) {
    try {
      if (typeof target[method] === "function") {
        target[method]();
        return `${method}()`;
      }
    } catch {}
  }
  return "";
}
function wpsConnectorEtSetOutlineVisibility(range, visible) {
  for (const target of wpsConnectorEtOutlineTargets(range)) {
    if (wpsConnectorSafeSet(target, "ShowDetail", visible)) return true;
  }
  return false;
}
function wpsConnectorEtReadOutlineState(range, includeRows = false, bounds = null, sheet = null) {
  const read = (name) => {
    try {
      const value = wpsConnectorMember(range, name);
      return value === "" || value === undefined ? null : value;
    } catch { return null; }
  };
  const state = { outlineLevel: read("OutlineLevel"), hidden: read("Hidden"), showDetail: read("ShowDetail") };
  if (includeRows && bounds && sheet && bounds.rowCount <= 200) {
    state.rows = [];
    for (let row = bounds.startRow; row <= bounds.endRow; row += 1) {
      try {
        const rowRange = wpsConnectorEtOutlineRange(sheet, { ...bounds, startRow: row, endRow: row, rowCount: 1, address: `${row}:${row}` });
        state.rows.push({ row, outlineLevel: wpsConnectorMember(rowRange, "OutlineLevel") || null, hidden: wpsConnectorMember(rowRange, "Hidden") || null, showDetail: wpsConnectorMember(rowRange, "ShowDetail") || null });
      } catch { state.rows.push({ row, outlineLevel: null, hidden: null, showDetail: null }); }
    }
  }
  return state;
}
function wpsConnectorEtOutlineRanges(input = {}) {
  const ranges = Array.isArray(input.ranges) && input.ranges.length ? input.ranges : [{ startRow: input.startRow, endRow: input.endRow }];
  return ranges.map((item) => wpsConnectorEtOutlineBounds(input, item));
}
function wpsConnectorEtApplyRowOutline(input = {}, action) {
  const sheet = wpsConnectorSheet(input);
  const ranges = wpsConnectorEtOutlineRanges(input);
  const results = [];
  for (const bounds of ranges) {
    const range = wpsConnectorEtOutlineRange(sheet, bounds);
    const method = action === "group" ? "Group" : "Ungroup";
    const invoked = wpsConnectorEtInvokeOutline(range, method);
    if (!invoked) wpsConnectorFail("OUTLINE_UNSUPPORTED", `WPS Spreadsheet does not expose ${method}() for row ranges.`, { sheetName: String(wpsConnectorMember(sheet, "Name") || input.sheetName || ""), address: bounds.address, method });
    const visibilityRequested = action === "ungroup" ? true : input.collapsed;
    const visibilityApplied = visibilityRequested === undefined ? null : wpsConnectorEtSetOutlineVisibility(range, visibilityRequested !== true);
    const verification = wpsConnectorEtReadOutlineState(range, false, bounds, sheet);
    results.push({ ...bounds, method: invoked, visibilityApplied, verification, verified: true });
  }
  return { host: "et", sheetName: String(wpsConnectorMember(sheet, "Name") || input.sheetName || ""), action, ranges: results, affectedRowCount: results.reduce((sum, item) => sum + item.rowCount, 0), verified: results.every((item) => item.verified) };
}
// Narrow, native proof of a single outline level change; never collapse, replay, or guess mixed state.
function wpsConnectorEtRowOutlineVerified(input={}) {
  const {sheetName,startRow,endRow,expectedLevel,action}=input;
  const reject=(message)=>wpsConnectorFail("OUTLINE_PREFLIGHT_REFUSED",message,{possiblyApplied:false});
  if(typeof sheetName!=="string"||!sheetName.trim()||sheetName!==sheetName.trim()||!Number.isInteger(startRow)||!Number.isInteger(endRow)||startRow<1||endRow<startRow||endRow>1048576||endRow-startRow+1>100||!Number.isInteger(expectedLevel)||expectedLevel<1||expectedLevel>8||!['group','ungroup'].includes(action)||action==='group'&&expectedLevel===8||action==='ungroup'&&expectedLevel===1)reject("Explicit sheet, 1–100 rows, exact expected outline level and group/ungroup required.");
  const sheet=wpsConnectorSheet({sheetName});if(wpsConnectorMember(sheet,"Name")!==sheetName)reject("Exact native worksheet required.");
  const begin=Date.now(),guard=()=>{if(input.__wpsConnectorTarget?.documentKey&&wpsConnectorScope().documentKey!==input.__wpsConnectorTarget.documentKey)reject("Document changed.");};
  const snapshot=()=>{
    guard();const used=wpsConnectorMember(sheet,"UsedRange"),row=wpsConnectorMember(used,"Row"),column=wpsConnectorMember(used,"Column"),rowCount=wpsConnectorMember(wpsConnectorMember(used,"Rows"),"Count"),columnCount=wpsConnectorMember(wpsConnectorMember(used,"Columns"),"Count");
    if(![row,column,rowCount,columnCount].every(n=>Number.isInteger(n)&&n>0)||rowCount*columnCount>10000)reject("Native used-range content proof unavailable or over 10,000 cells.");
    const rawValues=wpsConnectorMember(used,"Value2"),rawFormulas=wpsConnectorMember(used,"Formula"),values=wpsConnectorEtTryMatrix(rawValues,{rowCount,columnCount}),formulas=wpsConnectorEtTryMatrix(rawFormulas,{rowCount,columnCount});
    if(rawValues===undefined||rawFormulas===undefined||!values||!formulas)reject("Native used-range matrices unreadable.");
    return {row,column,rowCount,columnCount,values,formulas};
  };
  const boundsFor=(a,b)=>({startRow:a,endRow:b,rowCount:b-a+1,address:`${a}:${b}`});
  const provenRange=(a,b)=>{const r=wpsConnectorEtOutlineRange(sheet,boundsFor(a,b));if(wpsConnectorMember(r,"Row")!==a||wpsConnectorMember(wpsConnectorMember(r,"Rows"),"Count")!==b-a+1||wpsConnectorMember(wpsConnectorMember(r,"Columns"),"Count")!==16384)reject("Exact full-row native range cannot be proven.");return r;};
  const scan=()=>{const states=[];for(let r=Math.max(1,startRow-1);r<=Math.min(1048576,endRow+1);r++){if(Date.now()-begin>20000)reject("Native proof budget reached.");guard();const t=provenRange(r,r),level=wpsConnectorMember(t,"OutlineLevel"),hidden=wpsConnectorMember(t,"Hidden");if(!Number.isInteger(level)||level<1||level>8||typeof hidden!=="boolean")reject("Native outline level or row visibility unreadable.");states.push({row:r,level,hidden});}return states;};
  const before=snapshot(),states=scan(),range=provenRange(startRow,endRow),method=action==='group'?"Group":"Ungroup";
  if(states.some(x=>x.row>=startRow&&x.row<=endRow&&(x.level!==expectedLevel||x.hidden)))reject("Rows must be visible and match one explicit expected level.");
  // Existing nested group boundary must not be altered by a partial ungroup.
  if(action==='ungroup'&&states.some(x=>(x.row<startRow||x.row>endRow)&&x.level>=expectedLevel))reject("Ungroup requires full isolated outline group boundaries.");
  if(typeof range[method]!=="function")reject("Native single exact row operation unavailable.");guard();
  let attempted=false;try{attempted=true;range[method]();const after=snapshot(),actual=scan(),expected=states.map(x=>x.row>=startRow&&x.row<=endRow?{...x,level:x.level+(action==='group'?1:-1)}:x),contentUnchanged=JSON.stringify(before)===JSON.stringify(after),outlineVerified=JSON.stringify(expected)===JSON.stringify(actual),ok=contentUnchanged&&outlineVerified;return {host:"et",sheetName,startRow,endRow,action,status:ok?"completed":"stopped",blocksOk:ok,verification:{ok,status:ok?"passed":"mismatch",contentUnchanged,outlineVerified,verifiedRows:actual,coverage:"used-range values/formulas and target + adjacent row level/visibility"},...(!ok?{failure:{code:"OUTLINE_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};}
  catch(error){return {host:"et",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"OUTLINE_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false}};}
}
function wpsConnectorEtReadRowOutline(input = {}) {
  const sheet = wpsConnectorSheet(input);
  const ranges = wpsConnectorEtOutlineRanges(input);
  const results = ranges.map((bounds) => {
    const range = wpsConnectorEtOutlineRange(sheet, bounds);
    return { ...bounds, ...wpsConnectorEtReadOutlineState(range, input.includeRows === true, bounds, sheet) };
  });
  return { host: "et", sheetName: String(wpsConnectorMember(sheet, "Name") || input.sheetName || ""), ranges: results, count: results.length };
}
function wpsConnectorAddressForCell(cell) {
  return String(wpsConnectorMember(cell, "Address", false, false) || wpsConnectorMember(cell, "Address") || "");
}
function wpsConnectorEtFindCells(input = {}) {
  const sheet = wpsConnectorSheet(input);
  const used = input.address ? wpsConnectorRange(input).range : (sheet.UsedRange || sheet.Range("A1:Z200"));
  const shape = wpsConnectorRangeShape(used);
  wpsConnectorEtAssertReadLimit(shape, input);
  const values = wpsConnectorNormalizeValues(wpsConnectorMember(used, "Value2"));
  const query = String(input.query || "");
  const needle = input.matchCase ? query : query.toLowerCase();
  const max = Number(input.maxResults || 50);
  const results = [];
  // 错误单元格 Value2 为 null：为空值格补一次逐格宿主文本，否则按错误文本搜不到。
  let textMatrix = null;
  let textMatrixAttempted = false;
  const readTextMatrix = () => {
    if (textMatrixAttempted) return textMatrix;
    textMatrixAttempted = true;
    if (shape.rowCount * shape.columnCount > WPS_CONNECTOR_ET_ERROR_SCAN_CELL_LIMIT) return null;
    textMatrix = wpsConnectorEtRangeMatrix(used, shape, (cell) => String(wpsConnectorSafeGet(cell, "Text") ?? ""), sheet);
    return textMatrix;
  };
  for (let r = 0; r < values.length && results.length < max; r += 1) {
    const row = Array.isArray(values[r]) ? values[r] : [values[r]];
    for (let c = 0; c < row.length && results.length < max; c += 1) {
      let raw = String(row[c] ?? "");
      if (raw === "" && query) {
        const texts = readTextMatrix();
        const alternative = texts?.[r]?.[c];
        if (alternative) raw = String(alternative);
      }
      const hay = input.matchCase ? raw : raw.toLowerCase();
      const ok = input.matchEntireCell ? hay === needle : hay.includes(needle);
      if (ok) {
        const rowNumber = shape.row + r;
        const columnNumber = shape.column + c;
        results.push({ address: wpsConnectorA1(rowNumber, columnNumber), value: raw, row: rowNumber, column: columnNumber });
      }
    }
  }
  return { host: "et", sheetName: String(wpsConnectorMember(sheet, "Name") || input.sheetName || ""), query, count: results.length, results };
}
// P0-1 配套归一化：把顶层 input.sheetName / input.forceText 下发给缺少自身值的 block。
// block 自身显式值优先；其余字段原样保留。preflight 与执行都必须基于归一化后的 blocks，
// 否则顶层 sheetName 根本进不了底层写入函数。
function wpsConnectorEtNormalizeBlocks(input = {}) {
  const blocks = Array.isArray(input.blocks) ? input.blocks : [];
  const topSheetName = input.sheetName;
  const topForceText = input.forceText;
  const topTreatLeadingEquals = input.treatLeadingEqualsAsFormula;
  return blocks.map((block) => {
    if (!block || typeof block !== "object" || Array.isArray(block)) return block;
    const normalized = { ...block };
    if (topSheetName !== undefined && (normalized.sheetName === undefined || normalized.sheetName === null || normalized.sheetName === "")) {
      normalized.sheetName = topSheetName;
    }
    if (topForceText !== undefined && normalized.forceText === undefined) {
      normalized.forceText = topForceText;
    }
    if (topTreatLeadingEquals !== undefined && normalized.treatLeadingEqualsAsFormula === undefined) {
      normalized.treatLeadingEqualsAsFormula = topTreatLeadingEquals;
    }
    return normalized;
  });
}
function wpsConnectorEtBlocksOverwritePreflight(blocks, input = {}) {
  const offending = [];
  for (const [index, block] of blocks.entries()) {
    if (!block || !block.address) continue;
    const hasContent = block.values !== undefined || Boolean(block.formulas) || (Array.isArray(block.formulaRanges) && block.formulaRanges.length > 0);
    if (!hasContent) continue;
    if (block.overwriteConfirmed === true || input.overwriteConfirmed === true) continue;
    let prepared;
    try {
      // 以"已确认"绕过本块自己的覆盖检查，这里只做统计；尺寸/地址错误留给该块自己的预检。
      prepared = wpsConnectorEtPrepareWrite({ ...block, sessionId: input.sessionId, overwriteConfirmed: true });
    } catch { continue; }
    const preview = wpsConnectorEtOverwritePreview(prepared);
    if (!preview.willOverwrite) continue;
    offending.push({ index, address: prepared.address || block.address, nonEmptyCellCount: preview.nonEmptyCellCount, targets: preview.targets });
  }
  return offending;
}
function wpsConnectorEtWriteBlocks(input = {}) {
  if (input.verifyAfterBatch === true || input.blocks?.some?.(b=>!!b?.format?.fontName)) return wpsConnectorEtWriteBlocksVerified(input);
  const blocks = wpsConnectorEtNormalizeBlocks(input);
  // 覆盖确认是整批前置条件：任一块会未授权覆盖就整批 0 写，不允许"前面几块已经写进去"。
  const offending = wpsConnectorEtBlocksOverwritePreflight(blocks, input);
  if (offending.length) {
    const results = blocks.map((block, index) => {
      const hit = offending.find((item) => item.index === index);
      return {
        index,
        address: block?.address || "",
        ok: false,
        skipped: !hit,
        steps: [],
        error: hit
          ? { code: "TARGET_RANGE_NOT_EMPTY", phase: `block:${index}`, message: `Target ranges contain non-empty cells (${hit.nonEmptyCellCount}). Set overwriteConfirmed=true to write.`, details: { address: hit.address, nonEmptyCellCount: hit.nonEmptyCellCount, targets: hit.targets } }
          : { code: "BATCH_PREFLIGHT_FAILED", phase: `block:${index}`, message: "Batch preflight failed; no block was written.", details: {} },
      };
    });
    return { host: "et", blockCount: blocks.length, okCount: 0, failedCount: results.length, preflightFailed: true, results };
  }
  const results = [];
  for (const [index, block] of blocks.entries()) {
    const steps = [];
    let blockForceText = false;
    let blockWarnings = null;
    try {
      if (!block.address) wpsConnectorFail("INVALID_ADDRESS", "blocks[].address is required.", { field: "blocks[].address", index });
      if (block.values !== undefined || block.formulas || block.formulaRanges || block.numberFormats) {
        const prepared = wpsConnectorEtPrepareWrite({
          ...block,
          sessionId: input.sessionId,
          overwriteConfirmed: block.overwriteConfirmed === true || input.overwriteConfirmed === true,
          skipOverwriteCheck: true,
        });
        const writeResult = wpsConnectorEtApplyPreparedWrite(prepared);
        blockForceText = writeResult.forceText === true;
        steps.push({ step: "write", ok: true, result: writeResult });
        // 写后必须回读：宿主静默忽略（受保护表等）时这一块要报失败，而不是 ok:true。
        let verification;
        try {
          verification = wpsConnectorEtVerifyPreparedWrite(prepared);
        } catch (error) {
          // 回读不可用时同样不能报 ok:true：这一块算失败，并说明原因。
          const failure = { code: "WRITE_VERIFICATION_UNAVAILABLE", phase: `block:${index}`, message: `The write could not be verified: ${error?.message || String(error)}`, details: { address: prepared.address, requestedAddress: block.address, sheetName: block.sheetName } };
          steps.push({ step: "verify", ok: false, error: failure });
          results.push({ index, address: block.address, ok: false, steps, error: failure });
          if (!input.continueOnError) break;
          continue;
        }
        if (verification.mismatchCount > 0) {
          const failure = wpsConnectorEtWriteFailure(prepared, verification, `block:${index}`);
          steps.push({ step: "verify", ok: false, error: failure });
          results.push({ index, address: block.address, ok: false, steps, error: failure });
          if (!input.continueOnError) break;
          continue;
        }
        // T2：归一化/推断等价只记 warning，这一块保持 ok:true，批量继续执行后续块。
        if (verification.warnings.length) steps.push({ step: "verify", ok: true, warnings: verification.warnings });
        blockWarnings = verification.warnings.length ? verification.warnings : null;
      }
      if (block.format) {
        steps.push({ step: "format", ok: true, result: wpsConnectorEtFormatRange({ ...block.format, sheetName: block.sheetName, address: block.address, sessionId: input.sessionId }) });
      }
      results.push({ index, address: block.address, ok: true, steps, forceText: blockForceText, ...(blockWarnings ? { warnings: blockWarnings } : {}) });
    } catch (error) {
      const details = wpsConnectorErrorDetails(error, `block:${index}`);
      // 写后格式失败也要记录前一步已写：steps 必须保留。
      results.push({ index, address: block.address || "", ok: false, steps, error: details });
      if (!input.continueOnError) break;
    }
  }
  return { host: "et", blockCount: blocks.length, okCount: results.filter((r) => r.ok).length, failedCount: results.filter((r) => !r.ok).length, results };
}
function wpsConnectorEtNormalizeCompareValue(value) {
  if (value === null || value === undefined) return "";
  if (typeof value === "number" && Object.is(value, -0)) return "0";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return String(value);
}
// T2 验证容差：宿主可能把全角标点回读成半角（或相反），也可能增删首尾/内部空白。
// 这些是"同一文本"的不同呈现，比较前统一归一化；归一化后相同不算差异、
// 至多作为 warning 报告给调用方，绝不能变成 WRITE_NOT_APPLIED / 中断批量。
function wpsConnectorEtNormalizePunctuationText(text) {
  // 全角 ASCII 区（U+FF01–U+FF5E：（）＋－＝，。：；等）折算成半角。
  return String(text ?? "").replace(/[\uFF01-\uFF5E]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0));
}
function wpsConnectorEtNormalizeCompareText(value) {
  return wpsConnectorEtNormalizePunctuationText(value).trim().replace(/\s+/g, " ");
}
// T2 容差：expected 是字符串而宿主把它推断成了数字/日期序列值 —— 只要这个数字
// 恰好是该字符串的标准推断结果（日期串/月-日串/纯数字/百分比），视为"推断等价"，
// 降级为 warning 而不是失败（forceText:false 逃生舱下这是宿主的合法行为）。
function wpsConnectorEtCoercionEquivalent(expected, actual) {
  if (typeof expected !== "string" || typeof actual !== "number" || !Number.isFinite(actual)) return false;
  const candidates = [String(expected).trim(), wpsConnectorEtNormalizeCompareText(expected)];
  for (const text of candidates) {
    if (!text) continue;
    const date = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(text);
    if (date) {
      const [year, month, day] = [Number(date[1]), Number(date[2]), Number(date[3])];
      const serial = Math.round((Date.UTC(year, month - 1, day) - Date.UTC(1899, 11, 30)) / 86400000);
      if (actual === serial) return true;
    }
    const monthDay = /^(\d{1,2})-(\d{1,2})$/.exec(text);
    if (monthDay) {
      // 宿主按"本月 M 月 D 日"推断出日期序列值（年份随运行时），或只保留日号。
      const year = new Date().getFullYear();
      for (const offset of [-1, 0, 1]) {
        const serial = Math.round((Date.UTC(year + offset, Number(monthDay[1]) - 1, Number(monthDay[2])) - Date.UTC(1899, 11, 30)) / 86400000);
        if (actual === serial) return true;
      }
      if (actual === Number(monthDay[2])) return true;
    }
    if (/^[+-]?\d+(?:\.\d+)?$/.test(text) && Number(text) === actual) return true;
    if (/^[+-]?\d+(?:\.\d+)?%$/.test(text) && Number(text.slice(0, -1)) / 100 === actual) return true;
  }
  return false;
}
// 单元格值比对分类：match / normalization(全角半角+空白) / coercion(文本→数字日期推断) / mismatch。
function wpsConnectorEtClassifyValueDiff(expected, actual) {
  const expectedText = wpsConnectorEtNormalizeCompareValue(expected);
  const actualText = wpsConnectorEtNormalizeCompareValue(actual);
  if (expectedText === actualText) return "match";
  if (expectedText !== "" && actualText !== "" && wpsConnectorEtNormalizeCompareText(expectedText) === wpsConnectorEtNormalizeCompareText(actualText)) return "normalization";
  if (wpsConnectorEtCoercionEquivalent(expected, actual)) return "coercion";
  return "mismatch";
}
function wpsConnectorEtVerificationWarning(kind, address, field, expected, actual) {
  return {
    kind,
    address: address ?? null,
    field,
    expected: expected ?? null,
    actual: actual ?? null,
    note: kind === "normalization"
      ? "Read-back differs only by full-width/half-width punctuation or whitespace normalization; treated as equivalent."
      : "The host coerced the intended text into a number/date serial; treated as equivalent-with-warning, not a write failure.",
  };
}
// 公式比较前去掉工作表引用两侧的单引号：WPS 回读 `=ROUND('复核报告结论表'!B5/10000,2)` 时
// 可能省掉引号变成 `=ROUND(复核报告结论表!B5/10000,2)`，两者是同一个公式。
// 只处理紧邻 ! 的 '...' 引用（'' 表示引用内的单引号）；双引号字符串字面量保持原样。
function wpsConnectorEtStripSheetReferenceQuotes(text) {
  let out = "";
  let index = 0;
  while (index < text.length) {
    const char = text[index];
    if (char === '"') {
      out += char;
      index += 1;
      while (index < text.length) {
        const ch = text[index];
        out += ch;
        index += 1;
        if (ch === '"') {
          if (text[index] === '"') { out += text[index]; index += 1; continue; }
          break;
        }
      }
      continue;
    }
    if (char === "'") {
      let cursor = index + 1;
      let name = "";
      let closed = false;
      while (cursor < text.length) {
        const ch = text[cursor];
        if (ch === "'") {
          if (text[cursor + 1] === "'") { name += "'"; cursor += 2; continue; }
          closed = true;
          cursor += 1;
          break;
        }
        name += ch;
        cursor += 1;
      }
      let look = cursor;
      while (look < text.length && /\s/.test(text[look])) look += 1;
      if (closed && text[look] === "!") {
        out += name + text.slice(cursor, look);
        index = look;
        continue;
      }
      out += char;
      index += 1;
      continue;
    }
    out += char;
    index += 1;
  }
  return out;
}
function wpsConnectorEtNormalizeFormulaText(value) {
  // 公式文本同样容忍全角/半角标点差异：宿主或调用方都可能以全角形式书写运算符/括号。
  return wpsConnectorEtNormalizePunctuationText(wpsConnectorEtStripSheetReferenceQuotes(String(value ?? "")))
    .replace(/\s+/g, "")
    .toLowerCase();
}
function wpsConnectorEtCompareValueMatrix(expected, actual, field, targetAddress) {
  const exp = wpsConnectorNormalizeValues(expected);
  const act = wpsConnectorNormalizeValues(actual);
  const diffs = [];
  for (let r = 0; r < exp.length && diffs.length < 20; r += 1) {
    const expRow = Array.isArray(exp[r]) ? exp[r] : [exp[r]];
    const actRow = Array.isArray(act[r]) ? act[r] : [act[r]];
    for (let c = 0; c < expRow.length && diffs.length < 20; c += 1) {
      // T2 容差：全角/半角标点与空白归一化后相同 = 匹配；文本→数字/日期推断 = 等价差异（tolerant 标记）。
      const classification = wpsConnectorEtClassifyValueDiff(expRow[c], actRow[c]);
      if (classification === "match" || classification === "normalization") continue;
      diffs.push({
        address: targetAddress, field, row: r + 1, col: c + 1, expected: expRow[c], actual: actRow[c] ?? null,
        ...(classification === "coercion" ? { tolerant: "coercion" } : {}),
      });
    }
  }
  return diffs;
}
function wpsConnectorEtCompareFormulaMatrix(expected, actual, targetAddress) {
  const exp = wpsConnectorNormalizeValues(expected);
  const act = wpsConnectorNormalizeValues(actual);
  const diffs = [];
  for (let r = 0; r < exp.length && diffs.length < 20; r += 1) {
    const expRow = Array.isArray(exp[r]) ? exp[r] : [exp[r]];
    const actRow = Array.isArray(act[r]) ? act[r] : [act[r]];
    for (let c = 0; c < expRow.length && diffs.length < 20; c += 1) {
      // Blank cells in the requested formula matrix mean "do not touch".
      if (!(typeof expRow[c] === "string" && expRow[c].trim())) continue;
      if (wpsConnectorEtNormalizeFormulaText(expRow[c]) !== wpsConnectorEtNormalizeFormulaText(actRow[c])) {
        diffs.push({ address: targetAddress, field: "formulas", row: r + 1, col: c + 1, expected: expRow[c], actual: actRow[c] ?? null });
      }
    }
  }
  return diffs;
}
function wpsConnectorEtVerifyBlockWrite(record, diffs) {
  const warnings = [], formatNormalizations = [];
  const block = record.block;
  const sheet = record.preparedWrite?.sheet || wpsConnectorSheet({ sheetName: block.sheetName });
  const targetAddress = record.output?.address || block.address;
  const range = sheet.Range(targetAddress);
  // values 里以 "=" 开头的串在 treatLeadingEqualsAsFormula=true（显式开启）时按公式写入，
  // 回读 Value2 得到的是计算结果：这些单元格必须改比公式文本，否则必然误报
  // WRITE_NOT_APPLIED（与 wpsConnectorEtVerifyPreparedWrite 同一规则）。
  const treatLeadingEqualsAsFormula = block.treatLeadingEqualsAsFormula === true;
  const derivedFormulas = block.values && treatLeadingEqualsAsFormula ? wpsConnectorLeadingEqualsToFormulas(block.values) : null;
  const actualFormulas = (block.values && (derivedFormulas || block.formulas))
    ? wpsConnectorNormalizeValues(wpsConnectorMember(range, "Formula") || wpsConnectorMember(range, "FormulaLocal"))
    : null;
  let expectedCount = 0;
  let checkedCount = 0;
  if (block.values !== undefined) {
    expectedCount += 1;
    checkedCount += 1;
    const expected = wpsConnectorNormalizeValues(block.values);
    const actualValues = wpsConnectorNormalizeValues(wpsConnectorMember(range, "Value2"));
    const startRow = Number(wpsConnectorMember(range, "Row")) || 1;
    const startColumn = Number(wpsConnectorMember(range, "Column")) || 1;
    for (let r = 0; r < expected.length && diffs.length < 20; r += 1) {
      const row = Array.isArray(expected[r]) ? expected[r] : [expected[r]];
      for (let c = 0; c < row.length && diffs.length < 20; c += 1) {
        const expectedFormula = block.formulas?.[r]?.[c] || (derivedFormulas && Array.isArray(derivedFormulas[r]) ? derivedFormulas[r][c] : "");
        if (typeof expectedFormula === "string" && expectedFormula.trim()) {
          const actualFormula = actualFormulas[r]?.[c] ?? "";
          if (wpsConnectorEtNormalizeFormulaText(expectedFormula) !== wpsConnectorEtNormalizeFormulaText(actualFormula)) {
            diffs.push({ address: wpsConnectorA1(startRow + r, startColumn + c), field: "formulas", expected: expectedFormula, actual: actualFormula || null });
          }
          continue;
        }
        const actualValue = actualValues[r]?.[c] ?? null;
        const intent = record.incremental ? globalThis.ConnectorIncremental.dateIntent(block,r,c) : null;
        if(intent==="native"){
          const cell = wpsConnectorEtCellAt(range,r+1,c+1,sheet);
          const shown = cell ? wpsConnectorMember(cell,"Text") : undefined;
          if(typeof actualValue!=="number" || !Number.isFinite(actualValue) || globalThis.ConnectorIncremental.calendarDisplay(shown)!==row[c]) diffs.push({address:wpsConnectorA1(startRow+r,startColumn+c),field:"nativeDate",expected:row[c],actual:actualValue,display:shown});
          continue;
        }
        const classification = intent==="text" ? (actualValue===row[c]?"match":"mismatch") : wpsConnectorEtClassifyValueDiff(row[c], actualValue);
        if (classification === "mismatch") {
          diffs.push({ address: wpsConnectorA1(startRow + r, startColumn + c), field: "values", expected: row[c], actual: actualValue });
        } else if (classification !== "match") {
          // T2：归一化/推断等价降级为 warning，块保持 ok，批量继续。
          if (warnings.length < 20) warnings.push(wpsConnectorEtVerificationWarning(classification, wpsConnectorA1(startRow + r, startColumn + c), "values", row[c], actualValue));
        }
      }
    }
  }
  if (block.formulas !== undefined || (Array.isArray(block.formulaRanges) && block.formulaRanges.length)) {
    const actual = wpsConnectorMember(range, "Formula") || wpsConnectorMember(range, "FormulaLocal");
    if (block.formulas !== undefined) {
      expectedCount += 1;
      checkedCount += 1;
      diffs.push(...wpsConnectorEtCompareFormulaMatrix(block.formulas, actual, targetAddress));
    }
    for (const item of (block.formulaRanges || [])) {
      expectedCount += 1;
      checkedCount += 1;
      const sub = sheet.Range(item.address);
      diffs.push(...wpsConnectorEtCompareFormulaMatrix(item.formulas, wpsConnectorMember(sub, "Formula") || wpsConnectorMember(sub, "FormulaLocal"), item.address));
    }
  }
  if (record.incremental && block.numberFormats !== undefined) {
    const shape = wpsConnectorRangeShape(range,block.numberFormats);
    const actual = wpsConnectorEtReadPropertyMatrix(range,shape,["NumberFormat","NumberFormatLocal"],{emptyValue:null},sheet);
    for(let r=0;r<shape.rowCount;r++)for(let c=0;c<shape.columnCount;c++){
      const value=actual?.[r]?.[c], expected=block.numberFormats[r][c];
      if(expected===null)continue;expectedCount++;
      if(typeof value!=="string"||!value)wpsConnectorFail("WRITE_VERIFICATION_UNAVAILABLE","Number format readback missing.",{address:targetAddress,row:r+1,column:c+1});
      checkedCount++;
      const matched=globalThis.ConnectorIncremental.numberFormatMatches(expected,value);
      if(!matched&&diffs.length<20)diffs.push({address:targetAddress,field:"numberFormats",row:r+1,col:c+1,expected,actual:value});
      if(matched&&expected!==value&&formatNormalizations.length<20)formatNormalizations.push({address:targetAddress,row:r+1,col:c+1,expected,actual:value,kind:"equivalent_number_format"});
    }
  }
  if (!record.incremental && block.format) {
    const format = block.format;
    if (typeof format.bold === "boolean") {
      expectedCount += 1;
      checkedCount += 1;
      const actual = Boolean(Number(wpsConnectorMember(range.Font, "Bold")));
      if (actual !== format.bold) diffs.push({ address: targetAddress, field: "bold", expected: format.bold, actual });
    }
    if (format.fillColor) {
      expectedCount += 1;
      checkedCount += 1;
      const expected = wpsConnectorColorValue(format.fillColor);
      const actual = Number(wpsConnectorMember(range.Interior, "Color"));
      if (expected !== actual) diffs.push({ address: targetAddress, field: "fillColor", expected, actual });
    }
    if (format.fontColor) {
      expectedCount += 1;
      checkedCount += 1;
      const expected = wpsConnectorColorValue(format.fontColor);
      const actual = Number(wpsConnectorMember(range.Font, "Color"));
      if (expected !== actual) diffs.push({ address: targetAddress, field: "fontColor", expected, actual });
    }
  }
  if(record.incremental&&block.format){
    const paths={bold:"Font.Bold",fillColor:"Interior.Color",fontColor:"Font.Color",fontName:"Font.Name",fontSize:"Font.Size",horizontalAlignment:"HorizontalAlignment",verticalAlignment:"VerticalAlignment",wrapText:"WrapText",rowHeight:"RowHeight",columnWidth:"ColumnWidth",border:"Borders.LineStyle",borderColor:"Borders.Color"};
    const shape=wpsConnectorRangeShape(range,[[null]]);
    for(const [field,expected] of Object.entries(block.format)){
      const path=paths[field];
      // A uniform range property is sufficient only when the host returns a concrete non-mixed value.
      // Otherwise read each addressed cell to avoid false success for partial formatting.
      const fontEvidence=field==="fontName"&&record.steps?.find(x=>x.step==="format")?.result?.fontVerification;
      if(fontEvidence?.ok===true&&fontEvidence.checkedCells===shape.rowCount*shape.columnCount&&record.incremental){
        expectedCount+=fontEvidence.checkedCells;checkedCount+=fontEvidence.checkedCells;continue;
      }
      const actual=field==="fontName"?wpsConnectorEtRequireNativeFontName(range,sheet,targetAddress,expected,"readback").names:wpsConnectorEtReadPropertyMatrix(range,shape,[path],{emptyValue:null},sheet);
      for(let r=0;r<shape.rowCount;r++)for(let c=0;c<shape.columnCount;c++){
        const value=actual?.[r]?.[c];expectedCount++;
        if(value===undefined||value===null||value===""||Number(value)===9999999)wpsConnectorFail("WRITE_VERIFICATION_UNAVAILABLE","Format readback missing.",{address:targetAddress,field,row:r+1,column:c+1});
        checkedCount++;
        const match=["rowHeight","columnWidth"].includes(field)?Number.isFinite(Number(value))&&Math.abs(Number(value)-Number(expected))<0.01:field==="border"?Number(value)===1:field==="borderColor"?Number(value)===Number(wpsConnectorColorValue(expected)):wpsConnectorEtFormatVerifyOne(field,expected,{[field]:value},range)===true;
        if(!match&&diffs.length<20)diffs.push({address:targetAddress,field,row:r+1,col:c+1,expected,actual:value});
      }
    }
  }
  return { expectedCount, checkedCount, warnings, formatNormalizations };
}
function wpsConnectorIncrementalSnapshot(range, block = {}, sheet = null, fontEvidence=null) {
  const values = wpsConnectorMember(range, "Value2");
  const formulas = wpsConnectorMember(range, "Formula");
  if (values === undefined || formulas === undefined) wpsConnectorFail("PLAN_SNAPSHOT_UNAVAILABLE", "Cannot prove current cell contents.");
  const shape=wpsConnectorRangeShape(range,values);
  const properties={bold:"Font.Bold",fillColor:"Interior.Color",fontColor:"Font.Color",fontName:"Font.Name",fontSize:"Font.Size",horizontalAlignment:"HorizontalAlignment",verticalAlignment:"VerticalAlignment",wrapText:"WrapText",rowHeight:"RowHeight",columnWidth:"ColumnWidth",border:"Borders.LineStyle",borderColor:"Borders.Color"};
  const exactFormats=Object.fromEntries(Object.keys(block.format||{}).map(k=>[k,k==="fontName"&&fontEvidence?fontEvidence.names:wpsConnectorEtReadPropertyMatrix(range,shape,[properties[k]],{emptyValue:null},sheet)]));
  return globalThis.ConnectorIncremental.signature(values, formulas, [
    block.numberFormats?wpsConnectorEtReadPropertyMatrix(range,shape,["NumberFormat","NumberFormatLocal"],{emptyValue:null},sheet):wpsConnectorMember(range,"NumberFormat"),exactFormats,
  ]);
}
// Pure axis geometry: only native RowHeight/ColumnWidth, no Value2/Formula,
// font, number-format or cell enumeration. Each axis is read exactly once per
// snapshot, including mixed widths. Range setter still writes one rectangle.
function wpsConnectorEtIsAxisOnly(block) {
  return block.format&&Object.keys(block.format).length>0&&Object.keys(block.format).every(k=>k==="columnWidth"||k==="rowHeight")&&block.values===undefined&&block.formulas===undefined&&block.numberFormats===undefined&&!block.formulaRanges?.length;
}
function wpsConnectorEtAxisState(sheet,range,address,format){
  const m=/^([A-Z]+)([0-9]+)(?::([A-Z]+)([0-9]+))?$/i.exec(address);
  if(!m)wpsConnectorFail("INVALID_ADDRESS","Pure dimension requires local A1 range.",{address});
  const col=v=>[...v.toUpperCase()].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
  const r1=Number(m[2]),r2=Number(m[4]||m[2]),c1=col(m[1]),c2=col(m[3]||m[1]);
  const state={},axes=[];
  for(const [field,expected] of Object.entries(format)){
    const columns=field==="columnWidth", prop=columns?"ColumnWidth":"RowHeight";
    const start=columns?c1:r1,end=columns?c2:r2;
    state[field]=[];
    for(let index=start;index<=end;index++){
      const axisAddress=wpsConnectorA1(columns?r1:index,columns?index:c1);
      const target=start===end?range:sheet.Range(axisAddress);
      const v=wpsConnectorMember(target,prop);
      if(v===null||v===undefined||v===""||!Number.isFinite(Number(v))||Number(v)<=0||Number(v)===9999999)wpsConnectorFail("WRITE_VERIFICATION_UNAVAILABLE","Native dimension readback unavailable.",{address:axisAddress,field});
      state[field].push(Number(v));axes.push({field,axis:index,expected,actual:Number(v)});
    }
  }
  return {snapshot:JSON.stringify(state),axes};
}
async function wpsConnectorEtAxisCheckpoint(block,expectedSnapshot,stage=()=>{},guard=()=>{}){
  const began=Date.now();
  stage(expectedSnapshot===undefined?"axis_snapshot":"axis_set");await globalThis.ConnectorIncremental.yieldUI();await guard();
  const {sheet,range,address}=wpsConnectorRange(block);
  const merged=wpsConnectorMember(range,"MergeCells");
  if(merged===true||merged===null||Number(merged)===-1)wpsConnectorFail("PLAN_MERGED_TARGET","Merged or mixed target requires an explicit structural workflow.");
  const before=wpsConnectorEtAxisState(sheet,range,address,block.format);
  if(expectedSnapshot===undefined)return {ok:true,snapshots:[before.snapshot]};
  if(before.snapshot!==expectedSnapshot)wpsConnectorFail("PLAN_TARGET_CHANGED","Dimension changed since preflight; no write.",{address});
  const readBeforeMs=Date.now()-began;
  const applyStarted=Date.now();
  for(const field of Object.keys(block.format))range[field==="columnWidth"?"ColumnWidth":"RowHeight"]=block.format[field];
  const applyMs=Date.now()-applyStarted;
  stage("axis_readback");await globalThis.ConnectorIncremental.yieldUI();await guard();const readStarted=Date.now();
  const after=wpsConnectorEtAxisState(sheet,range,address,block.format);
  const bad=after.axes.filter(a=>Math.abs(a.actual-a.expected)>=0.01);
  const result={host:"et",blocksOk:bad.length===0,verification:{ok:bad.length===0,status:bad.length?"mismatch":"passed",expectedCount:after.axes.length,checkedCount:after.axes.length,verifiedAxisCount:after.axes.length-bad.length,axisReadback:after.axes,missingCount:0,mismatchCount:bad.length,diffs:bad},timings:{readBeforeMs,applyMs,readAfterMs:Date.now()-readStarted,totalMs:Date.now()-began},axisOnly:true};
  if(bad.length)result.results=[{error:{code:"WRITE_NOT_APPLIED",message:"Dimension differs after native write; reconcile only this axis.",details:{address,diffs:bad}}}];
  return result;
}
function wpsConnectorEtWriteBlocksVerified(input = {}, control = null) {
  const blocks = wpsConnectorEtNormalizeBlocks(input);
  const batchId = `et-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
  const timings = { totalMs: 0 };
  const started = Date.now();
  const records = [];
  let preflightFailed = false;
  // Phase 1: preflight every block without writing; any failure means zero writes.
  for (let index = 0; index < blocks.length; index += 1) {
    const block = blocks[index] || {};
    const record = { index, block, ready: false, ok: false, steps: [], hasWrite: false, hasFormat: false };
    records.push(record);
    try {
      if (!block.address) wpsConnectorFail("INVALID_ADDRESS", "blocks[].address is required.", { field: "blocks[].address", index });
      record.hasWrite = block.values !== undefined || Boolean(block.formulas || block.formulaRanges || block.numberFormats);
      if (record.hasWrite) control?.progress?.("prepare_write");
      if (record.hasWrite) record.preparedWrite = wpsConnectorEtPrepareWrite({ ...block, sessionId: input.sessionId, overwriteConfirmed: block.overwriteConfirmed === true || input.overwriteConfirmed === true });
      if (block.format) {
        control?.progress?.("prepare_format");
        const target=wpsConnectorRange({ sheetName: block.sheetName, address: block.address });
        if(block.format.fontName)record.fontEvidence=wpsConnectorEtRequireNativeFontName(target.range,target.sheet,target.address,block.format.fontName);
        wpsConnectorAlignment(block.format.horizontalAlignment, "horizontalAlignment");
        wpsConnectorAlignment(block.format.verticalAlignment, "verticalAlignment");
        record.hasFormat = true;
      }
      if (control) {
        control.progress?.("native_snapshot");
        record.incremental=true;
        if(record.preparedWrite)record.preparedWrite.incremental=true;
        const { range, sheet } = wpsConnectorRange({ sheetName: block.sheetName, address: block.address });
        const merged = wpsConnectorMember(range, "MergeCells");
        if (merged === true || merged === null || Number(merged) === -1) wpsConnectorFail("PLAN_MERGED_TARGET", "Merged or mixed target requires an explicit structural workflow.");
        record.snapshot = wpsConnectorIncrementalSnapshot(range,block,sheet,record.fontEvidence);
        if (control.expectedSnapshots && record.snapshot !== control.expectedSnapshots[index]) wpsConnectorFail("PLAN_TARGET_CHANGED", "Target changed since preflight; stopped before this chunk.");
      }
      record.ready = true;
    } catch (error) {
      preflightFailed = true;
      record.error = wpsConnectorErrorDetails(error, `block:${index}`);
    }
  }
  if (preflightFailed) {
    const results = records.map((record) => ({
      index: record.index,
      address: record.block.address || "",
      ok: false,
      skipped: record.ready === true,
      steps: [],
      error: record.error || { code: "BATCH_PREFLIGHT_FAILED", message: "Batch preflight failed; no block was written.", details: {} },
    }));
    return {
      host: "et", batchId, verifyAfterBatch: true, preflightFailed: true,
      blockCount: blocks.length, okCount: 0, failedCount: results.length, results,
      verification: { status: "preflight_failed", ok: false, expectedCount: 0, checkedCount: 0, mismatchCount: 0, diffs: [], truncated: false },
      timings: { ...timings, totalMs: Date.now() - started },
    };
  }
  if (control?.preflightOnly) return { host: "et", ok: true, snapshots: records.map(record => record.snapshot) };
  // Phase 2: apply writes/formats. A host write failure stops unless continueOnError=true.
  let stopped = false;
  for (const record of records) {
    if (stopped) {
      record.skipped = true;
      record.error = { code: "NOT_PROCESSED", message: "Block was not processed because an earlier block failed.", details: {} };
      continue;
    }
    try {
      if (record.hasWrite) {
        record.output = wpsConnectorEtApplyPreparedWrite(record.preparedWrite);
        record.steps.push({ step: "write", ok: true, result: record.output });
      }
      if (record.hasFormat) {
        record.steps.push({ step: "format", ok: true, result: wpsConnectorEtFormatRange({ ...record.block.format, sheetName: record.block.sheetName, address: record.block.address, sessionId: input.sessionId },{fontPreflightVerified:!!record.fontEvidence}) });
      }
      record.ok = true;
    } catch (error) {
      record.ok = false;
      record.error = wpsConnectorErrorDetails(error, `block:${record.index}`);
      if (!input.continueOnError) stopped = true;
    }
  }
  // Phase 3: one logical verification pass over applied blocks (readback per block).
  const diffs = [];
  const verificationWarnings = [], formatNormalizations = [];
  let expectedCount = 0;
  let checkedCount = 0;
  let verificationError = records.find(record=>!record.ok&&record.error?.details?.field==="fontName")?.error||null;
  try {
    for (const record of records) {
      if (!record.ok) continue;
      const blockDiffs = [];
      let counted;
      try {
        counted = wpsConnectorEtVerifyBlockWrite(record, blockDiffs);
      } catch (error) {
        // 块级归因：这一块回读不了，同样不能留在 ok:true 里。
        record.ok = false;
        record.error = { code: "WRITE_VERIFICATION_UNAVAILABLE", phase: `block:${record.index}`, message: `The block could not be verified: ${error?.message || String(error)}`, details: { address: record.output?.address || record.block.address, requestedAddress: record.block.address, sheetName: record.block.sheetName } };
        record.steps.push({ step: "verify", ok: false, error: record.error });
        verificationError = verificationError || record.error;
        continue;
      }
      expectedCount += counted.expectedCount;
      checkedCount += counted.checkedCount;
      formatNormalizations.push(...(counted.formatNormalizations||[]));
      if (counted.warnings?.length) {
        record.warnings = counted.warnings;
        record.steps.push({ step: "verify", ok: true, warnings: counted.warnings });
        verificationWarnings.push(...counted.warnings);
      }
      diffs.push(...blockDiffs);
      if (blockDiffs.length === 0) continue;
      // 块级归因：这一块没写进去就必须 ok:false，不能只在汇总里报 mismatch。
      const prepared = record.preparedWrite || {
        address: record.output?.address || record.block.address,
        requestedAddress: record.block.address,
        sheet: wpsConnectorSheet({ sheetName: record.block.sheetName }),
        fallbackSheetName: record.block.sheetName,
      };
      const failure = wpsConnectorEtWriteFailure(prepared, {
        expectedCount: counted.expectedCount,
        checkedCount: counted.checkedCount,
        mismatchCount: blockDiffs.length,
        diffs: blockDiffs.slice(0, 20),
        truncated: blockDiffs.length > 20,
        sheetProtected: wpsConnectorEtSheetProtection(prepared.sheet),
      }, `block:${record.index}`);
      record.ok = false;
      record.error = failure;
      record.steps.push({ step: "verify", ok: false, error: failure });
    }
  } catch (error) {
    verificationError = wpsConnectorErrorDetails(error, "verification");
  }
  const verification = verificationError
    ? { status: "error", ok: false, expectedCount, checkedCount, mismatchCount: diffs.length, diffs: diffs.slice(0, 20), warnings: verificationWarnings, truncated: diffs.length > 20, error: verificationError }
    : {
        status: diffs.length === 0 ? (verificationWarnings.length === 0 ? "passed" : "passed_with_warnings") : "mismatch",
        ok: diffs.length === 0,
        expectedCount,
        checkedCount,
        mismatchCount: diffs.length,
        diffs: diffs.slice(0, 20),
        warnings: verificationWarnings,
        formatNormalizations:formatNormalizations.slice(0,20),
        truncated: diffs.length > 20,
      };
  const results = records.map((record) => {
    const output = { index: record.index, address: record.block.address || "", ok: record.ok, steps: record.steps || [] };
    if (record.output) output.forceText = record.output.forceText === true;
    if (record.warnings?.length) output.warnings = record.warnings;
    if (record.skipped) output.skipped = true;
    if (record.error) output.error = record.error;
    return output;
  });
  timings.totalMs = Date.now() - started;
  let repairSnapshot;
  if (control && blocks.length === 1 && verification.status === "mismatch" && results[0]?.error?.code === "WRITE_NOT_APPLIED" && !verification.truncated && !verificationWarnings.length) {
    try {
      const {range,sheet} = wpsConnectorRange({sheetName:blocks[0].sheetName,address:blocks[0].address});
      repairSnapshot = wpsConnectorIncrementalSnapshot(range,blocks[0],sheet);
    } catch {}
  }
  return {
    host: "et", batchId, verifyAfterBatch: true, blockCount: blocks.length,
    ...(typeof repairSnapshot === "string" ? { repairSnapshot } : {}),
    okCount: results.filter((item) => item.ok).length,
    failedCount: results.filter((item) => !item.ok).length,
    blocksOk: results.every((item) => item.ok) && verification.ok,
    results, verification, timings,
  };
}
function wpsConnectorWppSelection() {
  const app = wpsConnectorApp();
  const selection = app.Selection;
  const range = selection?.Range;
  const text = String(wpsConnectorCall(selection?.Text) || wpsConnectorCall(range?.Text) || "");
  const start = Number(wpsConnectorCall(range?.Start));
  const end = Number(wpsConnectorCall(range?.End));
  return { host: "wpp", text, length: text.length, start: Number.isFinite(start) ? start : null, end: Number.isFinite(end) ? end : null };
}
function wpsConnectorApplyOperationScope(input = {}) {
  if (input.operationScope?.mode !== "selection") return;
  const context = input.operationScope.context || {};
  if (Number.isFinite(Number(context.start)) && Number.isFinite(Number(context.end))) {
    wpsConnectorWppSelectRange({ start: Number(context.start), end: Number(context.end) });
  }
}
function wpsConnectorWppDocumentIdentity() {
  const app = wpsConnectorApp();
  return { host: "wpp", documentIdentity: wpsConnectorDocumentIdentity(app, "wpp") };
}
function wpsConnectorInteger(value, field, min = 0) {
  const n = Number(value);
  if (!Number.isInteger(n) || n < min) wpsConnectorFail("INVALID_ARGUMENT", `${field} must be an integer >= ${min}.`, { field, value });
  return n;
}
function wpsConnectorWppTextModel() {
  const app = wpsConnectorApp();
  const document = app.ActiveDocument;
  if (!document) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer active document is not available.");
  const content = document.Content || document.Range?.();
  if (!content) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer document range is not available.");
  const raw = String(wpsConnectorCall(content.Text) || "");
  const contentStart = Number(wpsConnectorMember(content, "Start") || 0);
  const normalizedToRaw = [];
  let text = "";
  for (let i = 0; i < raw.length; i += 1) {
    const ch = raw[i];
    if (ch === "\x07") continue;
    normalizedToRaw.push(i);
    text += ch === "\r" ? "\n" : ch;
  }
  return { app, document, content, raw, text, normalizedToRaw, contentStart };
}
function wpsConnectorWppNormalizeRangeText(value) {
  return String(value || "").replace(/\x07/g, "").replace(/\r/g, "\n");
}
function wpsConnectorWppRevisionState() {
  const app = wpsConnectorApp();
  const document = app.ActiveDocument;
  const view = app.ActiveWindow?.View;
  let revisionCount = null;
  try { revisionCount = Number(wpsConnectorMember(document?.Revisions, "Count") || 0); } catch {}
  return {
    trackChangesState: Boolean(wpsConnectorMember(document, "TrackRevisions")),
    revisionCount,
    revisionViewMode: wpsConnectorSafeGet(view, "RevisionsView"),
    showRevisionsAndComments: wpsConnectorSafeGet(view, "ShowRevisionsAndComments"),
    showInsertionsAndDeletions: wpsConnectorSafeGet(view, "ShowInsertionsAndDeletions"),
  };
}
function wpsConnectorWppWithRevisionView(viewMode, callback) {
  const view = wpsConnectorApp().ActiveWindow?.View;
  const mode = String(viewMode || "includeRevisions");
  if (!view || !["visibleOnly", "final", "original"].includes(mode)) return callback({ changed: false, mode });
  const snapshot = {
    revisionsView: wpsConnectorSafeGet(view, "RevisionsView"),
    showRevisionsAndComments: wpsConnectorSafeGet(view, "ShowRevisionsAndComments"),
    showInsertionsAndDeletions: wpsConnectorSafeGet(view, "ShowInsertionsAndDeletions"),
  };
  const attempts = [];
  const setView = (prop, value) => {
    try { view[prop] = value; attempts.push({ prop, value, ok: true }); }
    catch (error) { attempts.push({ prop, value, ok: false, message: error.message || String(error) }); }
  };
  if (mode === "visibleOnly" || mode === "final") {
    setView("RevisionsView", 0);
    setView("ShowRevisionsAndComments", false);
    setView("ShowInsertionsAndDeletions", false);
  } else if (mode === "original") {
    setView("RevisionsView", 1);
    setView("ShowRevisionsAndComments", false);
    setView("ShowInsertionsAndDeletions", false);
  }
  try {
    return callback({ changed: true, mode, attempts, snapshot });
  } finally {
    if (snapshot.revisionsView !== undefined) { try { view.RevisionsView = snapshot.revisionsView; } catch {} }
    if (snapshot.showRevisionsAndComments !== undefined) { try { view.ShowRevisionsAndComments = snapshot.showRevisionsAndComments; } catch {} }
    if (snapshot.showInsertionsAndDeletions !== undefined) { try { view.ShowInsertionsAndDeletions = snapshot.showInsertionsAndDeletions; } catch {} }
  }
}
function wpsConnectorWppRegisterRange(range, label = "range", prefetched = null) {
  const nativeStart = prefetched?.nativeStart ?? Number(wpsConnectorMember(range, "Start"));
  const nativeEnd = prefetched?.nativeEnd ?? Number(wpsConnectorMember(range, "End"));
  const text = prefetched?.text ?? wpsConnectorWppNormalizeRangeText(wpsConnectorCall(range?.Text));
  const rangeId = `${label}-${wpsConnectorHash([nativeStart, nativeEnd, text].join("\u001f"))}`;
  wpsConnectorRangeIdMap[rangeId] = { range: wpsConnectorWppRangeDuplicate(range) || range, nativeStart, nativeEnd, text, createdAt: Date.now() };
  return rangeId;
}
function wpsConnectorWppRangeById(rangeId) {
  const entry = wpsConnectorRangeIdMap[String(rangeId || "")];
  if (!entry?.range) wpsConnectorFail("RANGE_NOT_FOUND", "rangeId is not available in the current WPS pane session.", { rangeId });
  return entry;
}
function wpsConnectorWppNativeEnd(model, normalizedEnd) {
  if (normalizedEnd <= 0) return model.contentStart;
  if (normalizedEnd >= model.normalizedToRaw.length) return model.contentStart + model.raw.length;
  return model.contentStart + model.normalizedToRaw[normalizedEnd];
}
function wpsConnectorWppResolveRange(input = {}) {
  const model = wpsConnectorWppTextModel();
  const requestedStart = input.start === undefined ? 0 : wpsConnectorInteger(input.start, "start", 0);
  const requestedEnd = input.end === undefined ? model.text.length : wpsConnectorInteger(input.end, "end", 0);
  if (requestedEnd < requestedStart) wpsConnectorFail("INVALID_ARGUMENT", "end must be >= start.", { start: requestedStart, end: requestedEnd });
  const clampedStart = Math.min(requestedStart, model.text.length);
  const clampedEnd = Math.min(requestedEnd, model.text.length);
  const expected = model.text.slice(clampedStart, clampedEnd);
  const attempts = [];
  function makeRange(label, start, end) {
    const nativeStart = wpsConnectorWppNativeEnd(model, start);
    const nativeEnd = wpsConnectorWppNativeEnd(model, end);
    try {
      const range = typeof model.document.Range === "function" ? model.document.Range(nativeStart, nativeEnd) : null;
      if (!range) throw new Error("document.Range returned null");
      const resolvedText = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(range.Text));
      const exactMatch = resolvedText === expected;
      attempts.push({ label, start, end, nativeStart, nativeEnd, resolvedText, exactMatch });
      return { model, range, requestedStart, requestedEnd, resolvedStart: start, resolvedEnd: end, nativeStart, nativeEnd, requestedText: expected, resolvedText, exactMatch, attempts };
    } catch (error) {
      attempts.push({ label, start, end, error: error.message || String(error) });
      return null;
    }
  }
  let resolved = makeRange("direct-map", clampedStart, clampedEnd);
  if (resolved?.exactMatch || !expected) return resolved;
  const windowStart = Math.max(0, clampedStart - 80);
  const windowEnd = Math.min(model.text.length, clampedEnd + 80);
  const localIndex = model.text.slice(windowStart, windowEnd).indexOf(expected);
  if (localIndex >= 0) {
    const start = windowStart + localIndex;
    resolved = makeRange("nearby-text-search", start, start + expected.length) || resolved;
    if (resolved?.exactMatch) return resolved;
  }
  const globalIndex = expected ? model.text.indexOf(expected) : -1;
  if (globalIndex >= 0 && globalIndex !== clampedStart) {
    resolved = makeRange("global-text-search", globalIndex, globalIndex + expected.length) || resolved;
    if (resolved?.exactMatch) return resolved;
  }
  if (!resolved?.range) wpsConnectorFail("RANGE_RESOLUTION_FAILED", "Unable to resolve requested Writer range.", { requestedStart, requestedEnd, attempts });
  return resolved;
}
function wpsConnectorWppDocumentRange(input = {}) {
  const resolved = wpsConnectorWppResolveRange(input);
  return { app: resolved.model.app, document: resolved.model.document, content: resolved.model.content, text: resolved.model.text, start: resolved.requestedStart, end: resolved.requestedEnd, resolved };
}
function wpsConnectorWppReadDocumentText(input = {}) {
  return wpsConnectorWppWithRevisionView(input.viewMode, (viewInfo) => {
    const model = wpsConnectorWppTextModel();
    const start = input.start === undefined ? 0 : wpsConnectorInteger(input.start, "start", 0);
    const end = input.end === undefined ? model.text.length : wpsConnectorInteger(input.end, "end", 0);
    if (end < start) wpsConnectorFail("INVALID_ARGUMENT", "end must be >= start.", { start, end });
    const maxLength = input.maxLength === undefined ? 20000 : wpsConnectorInteger(input.maxLength, "maxLength", 1);
    const selected = model.text.slice(start, Math.min(end, model.text.length));
    return { host: "wpp", start, end, length: selected.length, truncated: selected.length > maxLength, textModel: "normalized-wps-range-v2", viewMode: input.viewMode || "includeRevisions", revisionState: wpsConnectorWppRevisionState(), viewApplied: viewInfo, text: selected.slice(0, maxLength) };
  });
}
function wpsConnectorWppSelectRange(input = {}) {
  let resolved = null;
  if (input.rangeId) {
    const entry = wpsConnectorWppRangeById(input.rangeId);
    resolved = wpsConnectorWppResolvedFromRange(entry.range, input.expectedText || entry.text || "");
  } else {
    resolved = wpsConnectorWppResolveRange(input);
  }
  if (!resolved.exactMatch && input.failOnInexact === true) wpsConnectorFail("RANGE_MAPPING_DRIFT", "Selected range does not exactly match expected text.", { expectedText: resolved.requestedText || input.expectedText || "", resolvedText: resolved.resolvedText, attempts: resolved.attempts });
  if (typeof resolved.range.Select === "function") resolved.range.Select();
  else wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer range selection is not available.");
  const rangeId = wpsConnectorWppRegisterRange(resolved.range, "selection");
  return { host: "wpp", selected: true, rangeId, start: resolved.requestedStart, end: resolved.requestedEnd, text: resolved.resolvedText, requestedStart: resolved.requestedStart, requestedEnd: resolved.requestedEnd, resolvedStart: resolved.resolvedStart, resolvedEnd: resolved.resolvedEnd, nativeStart: resolved.nativeStart, nativeEnd: resolved.nativeEnd, expectedText: resolved.requestedText || input.expectedText || "", resolvedText: resolved.resolvedText, exactMatch: resolved.exactMatch, attempts: resolved.attempts };
}


function wpsConnectorWppNativeToNormalized(model, nativeOffset) {
  const rawOffset = Math.max(0, Number(nativeOffset || 0) - model.contentStart);
  let lo = 0;
  let hi = model.normalizedToRaw.length;
  while (lo < hi) {
    const mid = lo + Math.floor((hi - lo) / 2);
    if (model.normalizedToRaw[mid] < rawOffset) lo = mid + 1;
    else hi = mid;
  }
  return lo < model.normalizedToRaw.length ? lo : model.text.length;
}
function wpsConnectorWppRangeDetails(range, options = {}) {
  const model = options.model || wpsConnectorWppTextModel();
  const nativeStart = Number(wpsConnectorSafeGet(range, "Start"));
  const nativeEnd = Number(wpsConnectorSafeGet(range, "End"));
  const start = Number.isFinite(nativeStart) ? wpsConnectorWppNativeToNormalized(model, nativeStart) : null;
  const end = Number.isFinite(nativeEnd) ? wpsConnectorWppNativeToNormalized(model, nativeEnd) : null;
  const text = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(range?.Text));
  return { start, end, normalizedStart: start, normalizedEnd: end, nativeStart: Number.isFinite(nativeStart) ? nativeStart : null, nativeEnd: Number.isFinite(nativeEnd) ? nativeEnd : null, text, selectedText: text, length: text.length, ...(options.context || wpsConnectorWppRangeContext(range)) };
}
function wpsConnectorWppSelectionRange() {
  const range = wpsConnectorApp().Selection?.Range;
  if (!range) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer selection range is not available.");
  return range;
}
function wpsConnectorWppOptionalRange(input = {}) {
  if (input.start !== undefined || input.end !== undefined) return wpsConnectorWppResolveRange({ start: input.start ?? 0, end: input.end ?? input.start ?? 0 }).range;
  return wpsConnectorWppSelectionRange();
}
function wpsConnectorWppGetSelectionRange() {
  return { host: "wpp", selection: wpsConnectorWppRangeDetails(wpsConnectorWppSelectionRange()) };
}
function wpsConnectorWppNavigateVerified(input={}){
  const core=globalThis.ConnectorIncremental,before=wpsConnectorWppStrictDocumentSnapshot(),doc=before.model.document;
  const fail=(message,possiblyApplied=false)=>wpsConnectorFail("NAVIGATION_UNVERIFIED",message,{possiblyApplied});
  let range,expectedText=null,tableValues=null;
  if(input.kind==="paragraph"){
    if(!Number.isInteger(input.paragraphIndex)||input.paragraphIndex<1||typeof input.expectedText!=="string"||!input.expectedText.length)fail("Exact paragraph index/text required.");
    range=wpsConnectorWppParagraphRange(input.paragraphIndex).range;expectedText=input.expectedText;
    const text=wpsConnectorWppNormalizeRangeText(wpsConnectorMember(range,"Text")).replace(/\n+$/,"");
    if(text!==expectedText)fail("Native paragraph text differs; no selection changed.");
  }else if(input.kind==="table"){
    if(!Number.isInteger(input.tableIndex)||input.tableIndex<1)fail("Exact native table index required.");
    tableValues=core.verifiedTableMatrix(input.expectedValues,input.expectedValuesJson);
    const table=doc.Tables.Item(input.tableIndex);
    if(!table||JSON.stringify(wpsConnectorWppStrictTableValues(table).values)!==JSON.stringify(tableValues))fail("Exact table values differ; no selection changed.");
    range=table.Range;
  }else if(input.kind==="range"){
    if(!Number.isInteger(input.nativeStart)||!Number.isInteger(input.nativeEnd)||input.nativeStart<before.model.contentStart||input.nativeEnd<=input.nativeStart||input.nativeEnd-input.nativeStart>12000||typeof input.expectedText!=="string")fail("Exact native range/expectedText required.");
    range=doc.Range(input.nativeStart,input.nativeEnd);expectedText=input.expectedText;
    if(Number(wpsConnectorMember(range,"Start"))!==input.nativeStart||Number(wpsConnectorMember(range,"End"))!==input.nativeEnd||wpsConnectorWppNormalizeRangeText(wpsConnectorMember(range,"Text"))!==expectedText)fail("Native range/text differs; no selection changed.");
  }else fail("kind must be paragraph, table or range.");
  const start=Number(wpsConnectorMember(range,"Start")),end=Number(wpsConnectorMember(range,"End"));
  if(!Number.isInteger(start)||!Number.isInteger(end)||end<=start||typeof range.Select!=="function")fail("Native selection target unavailable.");
  try{range.Select();const actual=wpsConnectorWppSelectionRange(),a=Number(wpsConnectorMember(actual,"Start")),b=Number(wpsConnectorMember(actual,"End")),after=wpsConnectorWppStrictDocumentSnapshot();
    const ok=a===start&&b===end&&after.raw===before.raw&&JSON.stringify(after.bounds)===JSON.stringify(before.bounds);
    if(!ok)fail("Native active selection does not match exact target, or document changed.",true);
    return {host:"wpp",kind:input.kind,selected:true,nativeStart:a,nativeEnd:b,verification:{ok:true,status:"passed",documentTextAndTableBoundsPreserved:true}};
  }catch(e){fail("Native selection not verified; no text write performed.",true);}
}
function wpsConnectorWppSelectParagraph(input = {}) {
  const index = wpsConnectorInteger(input.index, "index", 1);
  const paragraphs = wpsConnectorApp().ActiveDocument?.Paragraphs;
  const count = Number(wpsConnectorSafeGet(paragraphs, "Count") || 0);
  if (!paragraphs || index > count) wpsConnectorFail("PARAGRAPH_NOT_FOUND", "Paragraph not found: " + index, { index, paragraphCount: count });
  const paragraph = paragraphs.Item(index);
  const range = paragraph?.Range;
  if (!range?.Select) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer paragraph selection is not available.");
  range.Select();
  return { host: "wpp", selected: true, paragraphIndex: index, paragraphCount: count, affectedRange: wpsConnectorWppRangeDetails(range) };
}
function wpsConnectorWppSelectCurrentParagraph() {
  const paragraphs = wpsConnectorApp().Selection?.Paragraphs;
  let paragraph = null;
  try { paragraph = paragraphs?.Item(1); } catch {}
  const range = paragraph?.Range;
  if (!range?.Select) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer current paragraph selection is not available.");
  range.Select();
  return { host: "wpp", selected: true, affectedRange: wpsConnectorWppRangeDetails(range) };
}
function wpsConnectorWppReadTextFormat(input = {}) {
  const range = wpsConnectorWppOptionalRange(input);
  const font = wpsConnectorSafeGet(range, "Font");
  const shading = wpsConnectorSafeGet(range, "Shading");
  return { host: "wpp", affectedRange: wpsConnectorWppRangeDetails(range), effectiveFormat: { fontName: wpsConnectorWppFontName(font), fontNameFarEast: wpsConnectorSafeGet(font, "NameFarEast"), fontNameAscii: wpsConnectorSafeGet(font, "NameAscii"), fontSize: wpsConnectorSafeGet(font, "Size"), bold: wpsConnectorBoolFormat(wpsConnectorSafeGet(font, "Bold")), italic: wpsConnectorBoolFormat(wpsConnectorSafeGet(font, "Italic")), underline: wpsConnectorUnderlineFormat(wpsConnectorSafeGet(font, "Underline")), color: wpsConnectorSafeGet(font, "Color"), highlightColor: wpsConnectorSafeGet(shading, "BackgroundPatternColor") } };
}
const WPS_CONNECTOR_WPP_PARAGRAPH_FORMAT_FIELDS = ["alignment", "lineSpacing", "lineSpacingRule", "lineSpacingValue", "lineSpacingRaw", "lineSpacingRuleRaw", "spaceBefore", "spaceAfter", "firstLineIndent", "leftIndent", "rightIndent", "keepWithNext", "pageBreakBefore"];
const WPS_CONNECTOR_WPP_FONT_FORMAT_FIELDS = ["fontName", "fontNameFarEast", "fontNameAscii", "fontSize", "bold", "italic", "underline", "color"];
function wpsConnectorWppFormatFieldSet(fields) {
  const list = fields instanceof Set ? [...fields] : fields;
  if (!Array.isArray(list) || !list.length) return null;
  return new Set(list.map((field) => String(field)).map((field) => field.startsWith("font.") ? field.slice(5) : field));
}
function wpsConnectorWppFontFormatSummary(range, fields = null) {
  const wanted = wpsConnectorWppFormatFieldSet(fields);
  if (wanted && !WPS_CONNECTOR_WPP_FONT_FORMAT_FIELDS.some((field) => wanted.has(field))) return {};
  const want = (name) => !wanted || wanted.has(name);
  const font = wpsConnectorSafeGet(range, "Font");
  const out = {};
  if (want("fontName")) out.fontName = wpsConnectorWppFontName(font);
  if (want("fontNameFarEast")) out.fontNameFarEast = wpsConnectorSafeGet(font, "NameFarEast");
  if (want("fontNameAscii")) out.fontNameAscii = wpsConnectorSafeGet(font, "NameAscii");
  if (want("fontSize")) out.fontSize = wpsConnectorSafeGet(font, "Size");
  if (want("bold")) out.bold = wpsConnectorBoolFormat(wpsConnectorSafeGet(font, "Bold"));
  if (want("italic")) out.italic = wpsConnectorBoolFormat(wpsConnectorSafeGet(font, "Italic"));
  if (want("underline")) out.underline = wpsConnectorUnderlineFormat(wpsConnectorSafeGet(font, "Underline"));
  if (want("color")) out.color = wpsConnectorSafeGet(font, "Color");
  return out;
}
function wpsConnectorWppLineSpacingRule(value) {
  const map = { single: 0, one: 0, onehalf: 1, "1.5": 1, double: 2, atleast: 3, atLeast: 3, fixed: 4, exactly: 4, exact: 4, multiple: 5 };
  if (value === undefined || value === null || value === "") return undefined;
  return map[String(value).replace(/\s+/g, "").toLowerCase()] ?? value;
}
function wpsConnectorWppLineSpacingSemantic(rule, raw) {
  const names = { 0: "single", 1: "oneAndHalf", 2: "double", 3: "atLeast", 4: "exactly", 5: "multiple" };
  const numericRule = Number(rule);
  if (numericRule === 5 && Number.isFinite(Number(raw))) return { lineSpacingRule: "multiple", lineSpacingValue: Number(raw) / 12, lineSpacingRaw: raw, lineSpacingRuleRaw: rule };
  if (numericRule === 4 && Number.isFinite(Number(raw))) return { lineSpacingRule: "exactly", lineSpacingValue: Number(raw), lineSpacingRaw: raw, lineSpacingRuleRaw: rule };
  if (numericRule === 3 && Number.isFinite(Number(raw))) return { lineSpacingRule: "atLeast", lineSpacingValue: Number(raw), lineSpacingRaw: raw, lineSpacingRuleRaw: rule };
  return { lineSpacingRule: names[numericRule] || rule, lineSpacingValue: raw, lineSpacingRaw: raw, lineSpacingRuleRaw: rule };
}
function wpsConnectorWppParagraphFormatSummary(range, fields = null) {
  const wanted = wpsConnectorWppFormatFieldSet(fields);
  const want = (name) => !wanted || wanted.has(name);
  if (wanted && !WPS_CONNECTOR_WPP_PARAGRAPH_FORMAT_FIELDS.some((field) => wanted.has(field))) return {};
  const pf = wpsConnectorSafeGet(range, "ParagraphFormat");
  const out = {};
  if (want("alignment")) out.alignment = wpsConnectorSafeGet(pf, "Alignment");
  const spacingFields = ["lineSpacing", "lineSpacingRule", "lineSpacingValue", "lineSpacingRaw", "lineSpacingRuleRaw"];
  if (!wanted || spacingFields.some((field) => wanted.has(field))) {
    const lineSpacing = wpsConnectorSafeGet(pf, "LineSpacing");
    const lineSpacingRule = wpsConnectorSafeGet(pf, "LineSpacingRule");
    const semantic = wpsConnectorWppLineSpacingSemantic(lineSpacingRule, lineSpacing);
    if (want("lineSpacing")) out.lineSpacing = lineSpacing;
    if (want("lineSpacingRule")) out.lineSpacingRule = semantic.lineSpacingRule;
    if (want("lineSpacingValue")) out.lineSpacingValue = semantic.lineSpacingValue;
    if (want("lineSpacingRaw")) out.lineSpacingRaw = semantic.lineSpacingRaw;
    if (want("lineSpacingRuleRaw")) out.lineSpacingRuleRaw = semantic.lineSpacingRuleRaw;
  }
  if (want("spaceBefore")) out.spaceBefore = wpsConnectorSafeGet(pf, "SpaceBefore");
  if (want("spaceAfter")) out.spaceAfter = wpsConnectorSafeGet(pf, "SpaceAfter");
  if (want("firstLineIndent")) out.firstLineIndent = wpsConnectorSafeGet(pf, "FirstLineIndent");
  if (want("leftIndent")) out.leftIndent = wpsConnectorSafeGet(pf, "LeftIndent");
  if (want("rightIndent")) out.rightIndent = wpsConnectorSafeGet(pf, "RightIndent");
  if (want("keepWithNext")) out.keepWithNext = wpsConnectorBoolFormat(wpsConnectorSafeGet(pf, "KeepWithNext"));
  if (want("pageBreakBefore")) out.pageBreakBefore = wpsConnectorBoolFormat(wpsConnectorSafeGet(pf, "PageBreakBefore"));
  return out;
}
function wpsConnectorWppParagraphLiteRange(range, model, paragraphIndex, text) {
  const nativeStart = Number(wpsConnectorSafeGet(range, "Start"));
  const nativeEnd = Number(wpsConnectorSafeGet(range, "End"));
  const start = Number.isFinite(nativeStart) && model ? wpsConnectorWppNativeToNormalized(model, nativeStart) : null;
  const end = Number.isFinite(nativeEnd) && model ? wpsConnectorWppNativeToNormalized(model, nativeEnd) : null;
  let isInsideTable = false;
  try { isInsideTable = Boolean(wpsConnectorMember(range, "Information", 12)); } catch {}
  let tableIndex = null;
  let cellRow = null;
  let cellColumn = null;
  try {
    const cells = range.Cells;
    if (Number(wpsConnectorSafeGet(cells, "Count") || 0)) {
      const cell = cells.Item(1);
      if (cell) { isInsideTable = true; cellRow = wpsConnectorSafeGet(cell, "RowIndex"); cellColumn = wpsConnectorSafeGet(cell, "ColumnIndex"); }
    }
  } catch {}
  if (isInsideTable) {
    try {
      const tables = wpsConnectorApp().ActiveDocument?.Tables;
      const tableCount = Number(wpsConnectorSafeGet(tables, "Count") || 0);
      for (let i = 1; i <= tableCount; i += 1) {
        const tr = tables.Item(i).Range;
        const ts = Number(wpsConnectorSafeGet(tr, "Start"));
        const te = Number(wpsConnectorSafeGet(tr, "End"));
        if (Number.isFinite(nativeStart) && nativeStart >= ts && nativeStart <= te) { tableIndex = i; break; }
      }
    } catch {}
  }
  return { start, end, normalizedStart: start, normalizedEnd: end, nativeStart: Number.isFinite(nativeStart) ? nativeStart : null, nativeEnd: Number.isFinite(nativeEnd) ? nativeEnd : null, text, selectedText: text, length: text.length, paragraphIndex, isInsideTable, tableIndex, cellRow, cellColumn };
}
function wpsConnectorWppMergeParagraphFormats(items, fields = null) {
  const allFields = ["alignment", "lineSpacing", "lineSpacingRule", "lineSpacingValue", "spaceBefore", "spaceAfter", "firstLineIndent", "leftIndent", "rightIndent", "keepWithNext", "pageBreakBefore"];
  const wanted = wpsConnectorWppFormatFieldSet(fields);
  const effective = {};
  const mixedFields = [];
  for (const field of allFields) {
    if (wanted && !wanted.has(field)) continue;
    const values = items.map((item) => item.format?.[field]);
    const first = values[0];
    const mixed = values.some((value) => String(value) !== String(first));
    effective[field] = mixed ? null : first;
    if (mixed) mixedFields.push(field);
  }
  return { effectiveFormat: effective, mixedFields };
}
function wpsConnectorWppParagraphIndexesFromInput(input = {}) {
  const paragraphs = wpsConnectorWppParagraphs();
  const count = Number(wpsConnectorSafeGet(paragraphs, "Count") || 0);
  let indexes = [];
  if (Array.isArray(input.paragraphIndexes) && input.paragraphIndexes.length) {
    indexes = input.paragraphIndexes.map((value) => wpsConnectorInteger(value, "paragraphIndexes", 1));
  } else if (input.startParagraphIndex !== undefined || input.endParagraphIndex !== undefined) {
    const start = wpsConnectorInteger(input.startParagraphIndex ?? input.endParagraphIndex, "startParagraphIndex", 1);
    const end = wpsConnectorInteger(input.endParagraphIndex ?? start, "endParagraphIndex", 1);
    if (end < start) wpsConnectorFail("INVALID_ARGUMENT", "endParagraphIndex must be >= startParagraphIndex.", { startParagraphIndex: start, endParagraphIndex: end });
    for (let i = start; i <= end; i += 1) indexes.push(i);
  }
  indexes = [...new Set(indexes)];
  for (const index of indexes) if (index > count) wpsConnectorFail("PARAGRAPH_NOT_FOUND", "Paragraph not found: " + index, { index, paragraphCount: count });
  return { paragraphCount: count, indexes };
}
/**
 * WPS Writer's Range.Style is a Style object in some builds (NameLocal/Name),
 * not a string. String(object) yields "[object Object]" in every read path, so
 * list_paragraphs returned a meaningless styleName. Resolve the object to its
 * style name while keeping the plain string shape old mocks and hosts use.
 */
function wpsConnectorWppStyleName(value) {
  if (value === undefined || value === null) return "";
  if (typeof value === "string" || typeof value === "number") {
    const text = String(value).trim();
    return text === "[object Object]" ? "" : text;
  }
  for (const key of ["NameLocal", "Name", "BuiltInStyleName", "StyleName"]) {
    try {
      const name = wpsConnectorSafeGet(value, key);
      if (name === undefined || name === null || name === value || typeof name === "object") continue;
      const text = String(name).trim();
      if (text && text !== "[object Object]") return text;
    } catch { /* 读取失败继续换下一个属性 */ }
  }
  return "";
}
function wpsConnectorWppRangeStyleName(range) {
  return wpsConnectorWppStyleName(wpsConnectorSafeGet(range, "Style"));
}
function wpsConnectorWppParagraphItemsFromRange(range, options = {}) {
  const model = options.model || wpsConnectorWppTextModel();
  const nativeStart = Number(wpsConnectorSafeGet(range, "Start"));
  const nativeEnd = Number(wpsConnectorSafeGet(range, "End"));
  const paragraphs = wpsConnectorWppParagraphs();
  const count = Number(wpsConnectorSafeGet(paragraphs, "Count") || 0);
  const fields = options.fields || null;
  const includeText = options.includeText !== false;
  const includeStyle = options.includeStyle !== false;
  const includeRange = options.includeRange !== false;
  const formatRequested = options.formatRequested !== false;
  const fontRequested = options.fontRequested !== false;
  const items = [];
  for (let i = 1; i <= count; i += 1) {
    let paragraphRange = null;
    try { paragraphRange = paragraphs.Item(i).Range; } catch { continue; }
    const ps = Number(wpsConnectorSafeGet(paragraphRange, "Start"));
    const pe = Number(wpsConnectorSafeGet(paragraphRange, "End"));
    if (!Number.isFinite(ps) || !Number.isFinite(pe)) continue;
    const overlaps = Number.isFinite(nativeStart) && Number.isFinite(nativeEnd) ? pe >= nativeStart && ps <= nativeEnd : false;
    if (!overlaps) continue;
    const rawText = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(paragraphRange?.Text));
    const text = rawText.replace(new RegExp("\\n+$", "g"), "");
    items.push({
      paragraphIndex: i,
      affectedRange: includeRange ? wpsConnectorWppParagraphLiteRange(paragraphRange, model, i, rawText) : null,
      textPreview: includeText ? text.slice(0, 240) : "",
      styleName: includeStyle ? wpsConnectorWppRangeStyleName(paragraphRange) : "",
      format: formatRequested ? wpsConnectorWppParagraphFormatSummary(paragraphRange, fields) : {},
      font: fontRequested ? wpsConnectorWppFontFormatSummary(paragraphRange, fields) : {},
    });
  }
  if (items.length) return items;
  const details = wpsConnectorWppRangeDetails(range);
  const rawText = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(range?.Text));
  return [{
    paragraphIndex: details.paragraphIndex,
    affectedRange: includeRange ? wpsConnectorWppParagraphLiteRange(range, model, details.paragraphIndex, rawText) : null,
    textPreview: includeText ? details.text.slice(0, 240) : "",
    styleName: includeStyle ? wpsConnectorWppRangeStyleName(range) : "",
    format: formatRequested ? wpsConnectorWppParagraphFormatSummary(range, fields) : {},
    font: fontRequested ? wpsConnectorWppFontFormatSummary(range, fields) : {},
  }];
}
function wpsConnectorWppApplyFontFormatToRange(range, format = {}) {
  const accepted = [];
  const rejected = [];
  const font = wpsConnectorSafeGet(range, "Font");
  const apply = (key, prop, value, convert) => {
    if (value === undefined) return;
    const ok = wpsConnectorSafeSet(font, prop, convert ? convert(value) : value);
    (ok ? accepted : rejected).push(`font.${key}`);
  };
  apply("fontName", "Name", format.fontName);
  apply("fontNameFarEast", "NameFarEast", format.fontNameFarEast);
  apply("fontNameAscii", "NameAscii", format.fontNameAscii);
  apply("fontSize", "Size", format.fontSize);
  apply("bold", "Bold", format.bold, (v) => v ? -1 : 0);
  apply("italic", "Italic", format.italic, (v) => v ? -1 : 0);
  apply("underline", "Underline", format.underline, (v) => v ? 1 : 0);
  apply("color", "Color", format.color, wpsConnectorColorValue);
  return { accepted, rejected };
}
function wpsConnectorWppResultOptions(input = {}) {
  return { summaryOnly: input.summaryOnly !== false, includeText: input.includeText === true, includeRanges: input.includeRanges === true };
}
function wpsConnectorWppParagraphFormatInput(input = {}) {
  const format = { ...(input.format || {}) };
  for (const key of ["alignment", "spaceBefore", "spaceAfter", "lineSpacing", "lineSpacingRule", "lineSpacingValue", "firstLineIndent", "leftIndent", "rightIndent", "keepWithNext", "pageBreakBefore"]) if (input[key] !== undefined) format[key] = input[key];
  return format;
}
function wpsConnectorWppSlimParagraphResult(result, input = {}) {
  const options = wpsConnectorWppResultOptions(input);
  if (!options.summaryOnly) return result;
  const slimParagraph = (item) => {
    const out = { paragraphIndex: item.paragraphIndex, ok: item.ok, matches: item.matches, differingFields: item.differingFields, acceptedFields: item.hostAcceptedFields, rejectedFields: item.hostRejectedFields };
    if (options.includeText) out.textPreview = item.textPreview;
    if (options.includeRanges) out.affectedRange = item.affectedRange;
    return Object.fromEntries(Object.entries(out).filter(([, value]) => value !== undefined));
  };
  const affected = result.affectedParagraphs || result.comparisons || [];
  const diffCount = result.diffCount ?? affected.reduce((sum, item) => sum + (Array.isArray(item.differingFields) ? item.differingFields.length : 0), 0);
  const out = { host: "wpp", ok: result.ok !== false, applied: result.applied, copied: result.copied, dryRun: result.dryRun, fastPath: result.fastPath, hostCallsSaved: result.hostCallsSaved, sourceParagraphIndex: result.sourceParagraphIndex, targetParagraphIndexes: result.targetParagraphIndexes || result.affectedParagraphIndexes, affectedCount: result.affectedCount ?? affected.length, affectedParagraphIndexes: result.affectedParagraphIndexes, acceptedFields: result.acceptedFields || result.hostAcceptedFields || [], rejectedFields: result.rejectedFields || result.hostRejectedFields || [], copiedFields: result.copiedFields, allMatch: result.allMatch, diffCount, elapsedMs: result.elapsedMs, includeFont: result.includeFont };
  if (options.includeText || options.includeRanges) out.paragraphs = affected.map(slimParagraph).filter((item) => Object.keys(item).length);
  return out;
}
function wpsConnectorWppApplyTextFormat(input = {}) {
  const range = wpsConnectorWppOptionalRange(input);
  const format = input.format || {};
  const accepted = [];
  const rejected = [];
  const font = wpsConnectorSafeGet(range, "Font");
  const shading = wpsConnectorSafeGet(range, "Shading");
  const apply = (key, object, prop, value, convert) => {
    if (value === undefined) return;
    const ok = wpsConnectorSafeSet(object, prop, convert ? convert(value) : value);
    (ok ? accepted : rejected).push(key);
  };
  apply("fontName", font, "Name", format.fontName);
  apply("fontSize", font, "Size", format.fontSize);
  apply("bold", font, "Bold", format.bold, (v) => v ? -1 : 0);
  apply("italic", font, "Italic", format.italic, (v) => v ? -1 : 0);
  apply("underline", font, "Underline", format.underline, (v) => v ? 1 : 0);
  apply("color", font, "Color", format.color, wpsConnectorColorValue);
  apply("highlightColor", shading, "BackgroundPatternColor", format.highlightColor, wpsConnectorColorValue);
  const readback = wpsConnectorWppReadTextFormat(input);
  return { host: "wpp", applied: accepted.length > 0, affectedRange: readback.affectedRange, effectiveFormat: readback.effectiveFormat, hostAcceptedFields: accepted, hostRejectedFields: rejected };
}
function wpsConnectorWppReadParagraphFormat(input = {}) {
  const started = Date.now();
  const indexed = wpsConnectorWppParagraphIndexesFromInput(input);
  const fields = wpsConnectorWppFormatFieldSet(input.fields);
  const includeText = input.includeText !== false;
  const includeStyle = input.includeStyle !== false;
  const includeRange = input.includeRange !== false;
  const includeFont = input.includeFont !== false;
  const formatRequested = !fields || WPS_CONNECTOR_WPP_PARAGRAPH_FORMAT_FIELDS.some((field) => fields.has(field));
  const fontRequested = includeFont && (!fields || WPS_CONNECTOR_WPP_FONT_FORMAT_FIELDS.some((field) => fields.has(field)));
  let items = [];
  if (indexed.indexes.length) {
    const model = wpsConnectorWppTextModel();
    items = indexed.indexes.map((paragraphIndex) => {
      const range = wpsConnectorWppParagraphRange(paragraphIndex).range;
      const rawText = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(range?.Text));
      const text = rawText.replace(new RegExp("\\n+$", "g"), "");
      return {
        paragraphIndex,
        affectedRange: includeRange ? wpsConnectorWppParagraphLiteRange(range, model, paragraphIndex, rawText) : null,
        textPreview: includeText ? text.slice(0, 240) : "",
        styleName: includeStyle ? wpsConnectorWppRangeStyleName(range) : "",
        format: formatRequested ? wpsConnectorWppParagraphFormatSummary(range, fields) : {},
        font: fontRequested ? wpsConnectorWppFontFormatSummary(range, fields) : {},
      };
    });
  } else {
    const range = wpsConnectorWppOptionalRange(input);
    items = wpsConnectorWppParagraphItemsFromRange(range, { fields, includeText, includeStyle, includeRange, formatRequested, fontRequested });
  }
  const merged = wpsConnectorWppMergeParagraphFormats(items, fields);
  return { host: "wpp", affectedRange: items[0]?.affectedRange || null, effectiveFormat: merged.effectiveFormat, mixedFields: merged.mixedFields, perParagraphFormats: items, elapsedMs: Date.now() - started };
}
function wpsConnectorWppApplyParagraphFormatToRange(range, format = {}) {
  const accepted = [];
  const rejected = [];
  const pf = wpsConnectorSafeGet(range, "ParagraphFormat");
  const apply = (key, prop, value, convert) => {
    if (value === undefined) return;
    const ok = wpsConnectorSafeSet(pf, prop, convert ? convert(value) : value);
    (ok ? accepted : rejected).push(key);
  };
  apply("alignment", "Alignment", wpsConnectorWppAlignment(format.alignment));
  apply("lineSpacingRule", "LineSpacingRule", wpsConnectorWppLineSpacingRule(format.lineSpacingRule));
  const lineSpacingValue = format.lineSpacingValue !== undefined && String(format.lineSpacingRule || "").toLowerCase() === "multiple" ? Number(format.lineSpacingValue) * 12 : format.lineSpacingValue;
  apply("lineSpacingValue", "LineSpacing", lineSpacingValue);
  apply("lineSpacing", "LineSpacing", format.lineSpacing);
  apply("spaceBefore", "SpaceBefore", format.spaceBefore);
  apply("spaceAfter", "SpaceAfter", format.spaceAfter);
  apply("firstLineIndent", "FirstLineIndent", format.firstLineIndent);
  apply("firstLineIndentChars", "CharacterUnitFirstLineIndent", format.firstLineIndentChars);
  apply("leftIndent", "LeftIndent", format.leftIndent);
  apply("rightIndent", "RightIndent", format.rightIndent);
  apply("keepWithNext", "KeepWithNext", format.keepWithNext, (v) => v ? -1 : 0);
  apply("pageBreakBefore", "PageBreakBefore", format.pageBreakBefore, (v) => v ? -1 : 0);
  return { accepted, rejected };
}
function wpsConnectorWppSetParagraph(input = {}) {
  const format = wpsConnectorWppParagraphFormatInput(input);
  const indexed = wpsConnectorWppParagraphIndexesFromInput(input);
  if (indexed.indexes.length) return wpsConnectorWppApplyParagraphFormatByIndexes({ ...input, paragraphIndexes: indexed.indexes, format });
  const range = wpsConnectorWppOptionalRange(input);
  const result = wpsConnectorWppApplyParagraphFormatToRange(range, format);
  const readback = wpsConnectorWppReadParagraphFormat(input);
  return { host: "wpp", paragraphFormatted: result.accepted.length > 0, applied: result.accepted.length > 0, affectedRange: readback.affectedRange, effectiveFormat: readback.effectiveFormat, hostAcceptedFields: result.accepted, hostRejectedFields: result.rejected };
}
function wpsConnectorWppStrictDocumentSnapshot(){
  const model=wpsConnectorWppTextModel(),doc=model.document,raw=model.raw;
  const paragraphs=doc.Paragraphs,tables=doc.Tables;
  const rawCount=wpsConnectorMember(paragraphs,"Count"),rawTableCount=wpsConnectorMember(tables,"Count"),count=Number(rawCount),tableCount=Number(rawTableCount);
  if(typeof raw!=="string"||raw.length>200000||!paragraphs||!tables||rawCount===null||rawCount===undefined||rawCount===""||rawTableCount===null||rawTableCount===undefined||rawTableCount===""||!Number.isInteger(count)||count<1||count>2000||!Number.isInteger(tableCount)||tableCount<0||tableCount>50)wpsConnectorFail("PLAN_DOCUMENT_FORMAT_UNVERIFIABLE","Complete bounded native document snapshot unavailable; nothing written.");
  const bounds=[];
  for(let i=1;i<=tableCount;i++){
    const range=tables.Item(i)?.Range,start=Number(wpsConnectorMember(range,"Start")),end=Number(wpsConnectorMember(range,"End"));
    if(!range||!Number.isInteger(start)||!Number.isInteger(end)||end<=start)wpsConnectorFail("PLAN_DOCUMENT_FORMAT_UNVERIFIABLE","Existing table bounds unavailable.");
    bounds.push([start,end]);
  }
  return {model,raw,count,bounds};
}
function wpsConnectorWppStrictParagraphTarget(snapshot,target){
  const range=wpsConnectorWppParagraphRange(target.index).range;
  const start=Number(wpsConnectorMember(range,"Start")),end=Number(wpsConnectorMember(range,"End"));
  const raw=wpsConnectorMember(range,"Text");
  const text=typeof raw==="string"?raw.replace(/\r\n|\r/g,"\n").replace(/\n+$/,""):null;
  if(!Number.isInteger(start)||!Number.isInteger(end)||end<=start||text!==target.expectedText||snapshot.bounds.some(([a,b])=>start<b&&end>a)||/[\x07]/.test(raw||""))wpsConnectorFail("PLAN_PARAGRAPH_TARGET_CHANGED","Body paragraph index/text/container could not be proven; nothing written.",{index:target.index,possiblyApplied:false});
  return range;
}
function wpsConnectorWppStrictParagraphFields(range,format){
  const out={},font=wpsConnectorMember(range,"Font"),pf=wpsConnectorMember(range,"ParagraphFormat");
  const alignment={0:"left",1:"center",2:"right",3:"justify"};
  for(const key of Object.keys(format)){
    let v;
    if(key==="fontSize")v=wpsConnectorMember(font,"Size");
    else if(key==="bold"||key==="italic"||key==="keepWithNext"||key==="pageBreakBefore"){const b=wpsConnectorMember(key==="keepWithNext"||key==="pageBreakBefore"?pf:font,key==="bold"?"Bold":key==="italic"?"Italic":key==="pageBreakBefore"?"PageBreakBefore":"KeepWithNext");v=b===true||b===-1||b===1?true:b===false||b===0?false:undefined;}
    else if(key==="alignment"){const a=wpsConnectorMember(pf,"Alignment");v=a===undefined||a===null||a===""?undefined:alignment[Number(a)];}
    else v=wpsConnectorMember(pf,key==="spaceBefore"?"SpaceBefore":key==="spaceAfter"?"SpaceAfter":key==="firstLineIndent"?"FirstLineIndent":key==="leftIndent"?"LeftIndent":key==="rightIndent"?"RightIndent":"CharacterUnitFirstLineIndent");
    if(v===undefined||v===null||v===""||typeof format[key]==="number"&&(typeof v!=="number"||!Number.isFinite(v)||Math.abs(v)>10000))wpsConnectorFail("PLAN_PARAGRAPH_FORMAT_UNVERIFIABLE","Requested native paragraph formatting field unavailable.",{field:key});
    out[key]=v;
  }return out;
}
function wpsConnectorWppStrictTableValues(table){
  const rawRows=wpsConnectorMember(wpsConnectorMember(table,"Rows"),"Count"),rawCols=wpsConnectorMember(wpsConnectorMember(table,"Columns"),"Count"),rows=Number(rawRows),cols=Number(rawCols);
  if(!Number.isInteger(rows)||!Number.isInteger(cols)||rows<1||cols<1||rows*cols>200)wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Native rectangular table dimensions unavailable or exceed verification limit.");
  const cells=[],values=[];
  for(let r=1;r<=rows;r++){
    const row=[];values.push(row);
    for(let c=1;c<=cols;c++){
      const range=table.Cell(r,c)?.Range,text=wpsConnectorMember(range,"Text");
      if(!range||typeof text!=="string")wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Native table cell text unavailable.",{row:r,column:c});
      row.push(text.replace(/\r?\x07$/,"").replace(/\r$/,""));cells.push({row:r,column:c,range});
    }
  }return {rows,cols,values,cells};
}
function wpsConnectorWppInsertTableVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,values=core.verifiedTableMatrix(input.values,input.valuesJson);
  if(input.location!=="DocumentEnd"||input.operationScope?.mode==="selection")wpsConnectorFail("PLAN_TABLE_LOCATION_INVALID","Verified native insertion only at explicit DocumentEnd.");
  const rev=wpsConnectorWppRevisionState();if(rev.trackChangesState||rev.revisionCount!==0)wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Verified insertion requires no tracked changes/revisions.");
  const before=wpsConnectorWppStrictDocumentSnapshot(),doc=before.model.document,tables=doc.Tables;
  const start=before.model.contentStart,end=Number(wpsConnectorMember(before.model.content,"End"));
  if(!Number.isInteger(start)||!Number.isInteger(end)||end<=start||typeof tables.Add!=="function"||typeof doc.Range!=="function")wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Native document end boundary unavailable; nothing written.",{reason:"native_bounds_or_add",possiblyApplied:false});
  let terminalMark=null;
  try{const last=doc.Range(end-1,end);if(Number(wpsConnectorMember(last,"Start"))===end-1&&Number(wpsConnectorMember(last,"End"))===end){const t=wpsConnectorMember(last,"Text");if(typeof t==="string")terminalMark=t;}}catch{}
  const rawOffsetProof=end-start===before.raw.length&&before.raw.endsWith("\r");
  const nativeTerminalProof=terminalMark!==null&&terminalMark.replace(/\r\n/g,"\r")==="\r";
  if(terminalMark!==null?!nativeTerminalProof:!rawOffsetProof)wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Native terminal paragraph mark cannot be proven; nothing written.",{reason:"terminal_paragraph_mark",nativeEnd:end,contentLength:before.raw.length,possiblyApplied:false});
  let target=null,position=end;
  // The document-end Range may be after the last paragraph mark or must be
  // collapsed immediately before that mark. No mutation is attempted until a
  // native collapsed range exists; verify placement and original body after.
  for(const at of [end,end-1]){try{const r=doc.Range(at,at);if(r&&Number(wpsConnectorMember(r,"Start"))===at&&Number(wpsConnectorMember(r,"End"))===at){target=r;position=at;break;}}catch{}}
  if(!target||before.bounds.some(([a,b])=>position>=a&&position<b))wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Cannot prove collapsed document-end outside existing tables; nothing written.");
  let attempted=false;
  try{
    attempted=true;const table=tables.Add(target,values.length,values[0].length);
    if(!table)wpsConnectorFail("TABLE_INSERT_UNVERIFIED","Native table creation returned no table.");
    const size=wpsConnectorWppTableSize(table);if(size.rowCount!==values.length||size.columnCount!==values[0].length)wpsConnectorFail("TABLE_INSERT_UNVERIFIED","Native table dimensions not as requested.");
    wpsConnectorWppWriteTableValues(table,values,values.length,values[0].length,{fastPath:"per-cell",skipOriginalRead:true,tableIsNew:true});
    const after=wpsConnectorWppStrictDocumentSnapshot(),count=after.bounds.length;
    const existingPreserved=count===before.bounds.length+1&&JSON.stringify(after.bounds.slice(0,-1))===JSON.stringify(before.bounds);
    const nativeLast=doc.Tables.Item(count),actual=wpsConnectorWppStrictTableValues(nativeLast);
    const [a,b]=after.bounds.at(-1)||[],offset=a-start,tail=b-start;
    const nativeEnd=Number(wpsConnectorMember(after.model.content,"End"));
    const rangeValid=Number.isInteger(offset)&&Number.isInteger(tail)&&offset>=0&&tail>offset&&tail<=after.raw.length&&nativeEnd-start===after.raw.length;
    const outside=rangeValid?after.raw.slice(0,offset)+after.raw.slice(tail):null;
    const oldOriginal=outside!==null&&(outside===before.raw||outside===before.raw+"\r"||outside+"\r"===before.raw);
    const oldPosition=rangeValid&&a>=end-1&&a<=end+1&&/^\r*$/.test(after.raw.slice(tail));
    // WPP table start/end are native text positions, not necessarily offsets
    // into Content.Text (cell/row boundary markers can use another mapping).
    // Re-read exact native prefix and suffix; validate returned coordinates as
    // well as their text. No guessing ranges from normalized output.
    let nativePrefix=null,nativeSuffix=null,nativeRangesChecked=false;
    const nativeText=(from,to)=>{
      const range=doc.Range(from,to);
      if(!range||Number(wpsConnectorMember(range,"Start"))!==from||Number(wpsConnectorMember(range,"End"))!==to)return null;
      const text=wpsConnectorMember(range,"Text");
      return typeof text==="string"?text:null;
    };
    const canonical=v=>v.replace(/\r\n/g,"\r");
    const prefixMatches=v=>{
      if(typeof v!=="string")return false;
      const old=canonical(before.raw),actual=canonical(v);
      // The native table may consume or add one terminal paragraph mark;
      // original paragraph contents and all internal separators remain exact.
      return actual===old||actual===old+"\r"||actual+"\r"===old;
    };
    // Use full native bounds and verify last table follows all earlier tables.
    const nativeBoundsValid=Number.isInteger(a)&&Number.isInteger(b)&&Number.isInteger(nativeEnd)&&after.model.contentStart===start&&a>=start&&b>a&&b<=nativeEnd&&before.bounds.every(([,last])=>last<=a);
    if(nativeBoundsValid){
      try{
        nativePrefix=nativeText(start,a);
        nativeSuffix=nativeText(b,nativeEnd);
        nativeRangesChecked=nativePrefix!==null&&nativeSuffix!==null;
      }catch{}
    }
    const nativeOriginal=nativeRangesChecked&&prefixMatches(nativePrefix);
    const nativePosition=nativeOriginal&&/^\r*$/.test(canonical(nativeSuffix));
    // The full native document must independently start with the exact
    // original paragraph text (only one terminal mark adjustment allowed).
    // This prevents a faulty Range.Text implementation from falsely passing.
    const prefixInFull=typeof nativePrefix==="string"&&canonical(after.raw).startsWith(canonical(nativePrefix));
    const nativeProof=nativePosition&&prefixInFull;
    // Native range proof, if available, takes precedence; contradictory
    // native evidence must not be ignored in favor of an offset heuristic.
    const originalPreserved=nativeRangesChecked?nativeOriginal&&prefixInFull:oldOriginal;
    const positionVerified=nativeRangesChecked?nativeProof:oldPosition;
    const boundaryProof=nativeRangesChecked?"native_ranges":"exact_raw_offsets";
    const boundaryDiagnostics={method:boundaryProof,oldContentLength:before.raw.length,newContentLength:after.raw.length,oldNativeEnd:end,newNativeEnd:nativeEnd,tableStart:a,tableEnd:b,nativeRangesChecked,prefixLength:nativePrefix?.length??null,suffixLength:nativeSuffix?.length??null,prefixMatches:!!nativeOriginal,fullTextPrefixMatches:!!prefixInFull};
    const valuesVerified=actual.rows===values.length&&actual.cols===values[0].length&&JSON.stringify(actual.values)===JSON.stringify(values);
    const ok=existingPreserved&&originalPreserved&&positionVerified&&valuesVerified;
    return {host:"wpp",insertedTable:ok,tableIndex:count,indexBase:1,status:ok?"completed":"stopped",blocksOk:ok,verification:{ok,status:ok?"passed":"mismatch",previousTables:before.bounds.length,tableCount:count,rowCount:actual.rows,columnCount:actual.cols,verifiedCells:valuesVerified?actual.rows*actual.cols:0,valuesVerified,positionVerified,originalTextPreserved:originalPreserved,otherTablesPreserved:existingPreserved,boundaryProof,boundaryDiagnostics},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"TABLE_INSERT_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};
  }catch(error){return {host:"wpp",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:error.code||"TABLE_INSERT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
}
// Plain-body anchor table insertion, using native collapsed document range only.
// Verify blank table position before filling cells, never select or try another boundary.
function wpsConnectorWppInsertTableAtAnchorVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=core.verifiedAnchorTablePlan(input,"wpp"),model=wpsConnectorWppTextModel(),doc=model.document;
  const track=wpsConnectorMember(doc,"TrackRevisions"),revisions=wpsConnectorMember(doc.Revisions,"Count"),tableCount=wpsConnectorMember(doc.Tables,"Count");
  if(![false,0].includes(track)||revisions!==0||tableCount!==0)wpsConnectorFail("PLAN_ANCHOR_UNVERIFIABLE","Native plain body with no tables or revisions required; nothing written.");
  const plain=wpsConnectorWppPlainParagraphSnapshot(model);
  if(plain.count>2000||model.raw.length>200000||plain.paragraphs.some(p=>/[\x00-\x08\x0a-\x1f]/.test(p))||model.raw.length+plan.values.flat().join("").length+2*plan.values.length*plan.values[0].length>200000)wpsConnectorFail("PLAN_ANCHOR_UNVERIFIABLE","Plain body exceeds snapshot budget or contains structural marks.");
  if(plain.paragraphs[plan.offset]!==plan.expectedText)wpsConnectorFail("PLAN_ANCHOR_CHANGED","Exact native anchor index/text changed; nothing written.");
  const anchor=doc.Paragraphs.Item(plan.index)?.Range,anchorStart=plain.start+plain.paragraphs.slice(0,plan.offset).reduce((n,p)=>n+p.length+1,0),anchorEnd=anchorStart+plan.expectedText.length+1;
  if(wpsConnectorMember(anchor,"Start")!==anchorStart||wpsConnectorMember(anchor,"End")!==anchorEnd||wpsConnectorMember(anchor,"Text")!==plan.expectedText+"\r")wpsConnectorFail("PLAN_ANCHOR_UNVERIFIABLE","Exact native anchor bounds/text unavailable.");
  if(typeof doc.Range!=="function"||typeof doc.Tables.Add!=="function")wpsConnectorFail("PLAN_ANCHOR_UNVERIFIABLE","Native table insertion unavailable.");
  const mark=doc.Range(anchorEnd-1,anchorEnd),position=plan.position==="before"?anchorStart:anchorEnd,target=doc.Range(position,position);
  if(wpsConnectorMember(mark,"Start")!==anchorEnd-1||wpsConnectorMember(mark,"End")!==anchorEnd||wpsConnectorMember(mark,"Text")!=="\r"||wpsConnectorMember(target,"Start")!==position||wpsConnectorMember(target,"End")!==position)wpsConnectorFail("PLAN_ANCHOR_UNVERIFIABLE","Native paragraph separator and collapsed table anchor cannot be proven.");
  const prefix=model.raw.slice(0,position-plain.start),suffix=model.raw.slice(position-plain.start);
  const read=(a,b)=>{const r=doc.Range(a,b),v=wpsConnectorMember(r,"Text");return Number(wpsConnectorMember(r,"Start"))===a&&Number(wpsConnectorMember(r,"End"))===b&&typeof v==="string"?v:null;};
  if(read(plain.start,position)!==prefix||read(position,plain.end)!==suffix)wpsConnectorFail("PLAN_ANCHOR_UNVERIFIABLE","Native original prefix/suffix differ from plain body; no write.");
  const proof=(expected)=>{
    const snapshot=wpsConnectorWppStrictDocumentSnapshot(),nativeEnd=Number(wpsConnectorMember(snapshot.model.content,"End")),[a,b]=snapshot.bounds[0]||[];
    if(snapshot.bounds.length!==1||snapshot.model.contentStart!==plain.start||!Number.isInteger(a)||!Number.isInteger(b)||!Number.isInteger(nativeEnd)||a<plain.start||b<=a||b>nativeEnd)return {ok:false,valuesVerified:false,positionVerified:false,originalTextPreserved:false};
    const item=doc.Tables.Item(1),actual=wpsConnectorWppStrictTableValues(item),p=read(plain.start,a),q=read(b,nativeEnd);
    const valuesVerified=actual.rows===expected.length&&actual.cols===expected[0].length&&JSON.stringify(actual.values)===JSON.stringify(expected);
    const originalTextPreserved=p===prefix&&(q===suffix||suffix===""&&q==="\r");
    const positionVerified=a===position&&originalTextPreserved;
    return {ok:valuesVerified&&positionVerified,valuesVerified,positionVerified,originalTextPreserved,rowCount:actual.rows,columnCount:actual.cols,tableCount:1,table:item};
  };
  let attempted=false;
  try{
    attempted=true;doc.Tables.Add(target,plan.values.length,plan.values[0].length);
    const blank=plan.values.map(row=>row.map(()=>"")),first=proof(blank);
    if(!first.ok){const {table,...v}=first;return {host:"wpp",status:"stopped",blocksOk:false,verification:{...v,ok:false,status:"mismatch",blankTableVerified:false},failure:{code:"TABLE_ANCHOR_INSERT_UNVERIFIED",possiblyApplied:true,replay:false},timings:{totalMs:Date.now()-began}};}
    for(let r=0;r<plan.values.length;r++)for(let c=0;c<plan.values[0].length;c++){
      const range=first.table.Cell(r+1,c+1)?.Range,old=wpsConnectorMember(range,"Text");
      if(typeof old!=="string"||old.replace(/\r?\x07$/,"").replace(/\r$/,"")!=="")throw Error("Native new table cell no longer blank.");
      range.Text=plan.values[r][c];const actual=wpsConnectorMember(first.table.Cell(r+1,c+1)?.Range,"Text");
      if(typeof actual!=="string"||actual.replace(/\r?\x07$/,"").replace(/\r$/,"")!==plan.values[r][c])throw Error("Native new table cell did not verify; stopped before next cell.");
    }
    const finalProof=proof(plan.values),{table,...v}=finalProof,ok=v.ok;
    return {host:"wpp",status:ok?"completed":"stopped",blocksOk:ok,tableIndex:1,indexBase:1,verification:{...v,ok,status:ok?"passed":"mismatch",anchorIndex:plan.index,position:plan.position,blankTableVerified:true,verifiedCells:v.valuesVerified?plan.values.length*plan.values[0].length:0,otherTablesPreserved:v.tableCount===1,boundaryProof:"native_ranges"},...(!ok?{failure:{code:"TABLE_ANCHOR_INSERT_UNVERIFIED",possiblyApplied:true,replay:false}}:{}),timings:{totalMs:Date.now()-began}};
  }catch(error){return {host:"wpp",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"TABLE_ANCHOR_INSERT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
}
function wpsConnectorWppStrictTableStyleFields(cell,format){
  const actual={},font=wpsConnectorMember(cell.range,"Font"),pf=wpsConnectorMember(cell.range,"ParagraphFormat");
  if(format.fontSize!==undefined){const v=wpsConnectorMember(font,"Size");if(typeof v!=="number"||!Number.isFinite(v)||v>1000)wpsConnectorFail("PLAN_TABLE_FORMAT_UNVERIFIABLE","Native cell font size unreadable.");actual.fontSize=v;}
  if(format.headerBold!==undefined&&cell.row===1){const v=wpsConnectorMember(font,"Bold");if(![true,false,0,1,-1].includes(v))wpsConnectorFail("PLAN_TABLE_FORMAT_UNVERIFIABLE","Native cell bold unreadable.");actual.headerBold=v===true||v===1||v===-1;}
  if(format.cellAlignment!==undefined){const v=wpsConnectorMember(pf,"Alignment"),a={0:"left",1:"center",2:"right",3:"justify"};if(v===""||v===null||v===undefined||!a[Number(v)])wpsConnectorFail("PLAN_TABLE_FORMAT_UNVERIFIABLE","Native cell alignment unreadable.");actual.cellAlignment=a[Number(v)];}
  return actual;
}
function wpsConnectorWppReplaceTableValuesVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=core.verifiedTableReplacePlan(input,"wpp");
  if(input.operationScope?.mode==="selection")wpsConnectorFail("PLAN_SCOPE_MISMATCH","Exact table scope required.");
  const rev=wpsConnectorWppRevisionState();if(rev.trackChangesState||rev.revisionCount!==0)wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","No tracked changes/revisions.");
  const before=wpsConnectorWppStrictDocumentSnapshot(),doc=before.model.document,table=doc.Tables.Item(plan.index);
  if(!table||!before.bounds[plan.index-1])wpsConnectorFail("PLAN_TABLE_TARGET_INVALID","Exact table missing.");
  const snapshots=()=>{const n=Number(wpsConnectorMember(doc.Tables,"Count"));if(!Number.isInteger(n)||n>50)wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Native table inventory unavailable.");return Array.from({length:n},(_,i)=>wpsConnectorWppStrictTableValues(doc.Tables.Item(i+1)).values);};
  const allBefore=snapshots();
  if(JSON.stringify(allBefore[plan.index-1])!==JSON.stringify(plan.before))wpsConnectorFail("PLAN_TABLE_TARGET_CHANGED","Exact table baselines differ; no write.");
  const outside=(snapshot)=>{
    const [a,b]=snapshot.bounds[plan.index-1]||[],start=snapshot.model.contentStart,end=Number(wpsConnectorMember(snapshot.model.content,"End"));
    if(!Number.isInteger(a)||!Number.isInteger(b)||a<start||b<=a||b>end||typeof doc.Range!=="function")return null;
    const text=(s,e)=>{const r=doc.Range(s,e),v=wpsConnectorMember(r,"Text");return Number(wpsConnectorMember(r,"Start"))===s&&Number(wpsConnectorMember(r,"End"))===e&&typeof v==="string"?v:null;};
    let prefix=null,suffix=null;try{prefix=text(start,a);suffix=text(b,end);}catch{}
    if(prefix!==null&&suffix!==null)return {prefix,suffix,method:"native_ranges"};
    if(end-start!==snapshot.raw.length)return null;
    return {prefix:snapshot.raw.slice(0,a-start),suffix:snapshot.raw.slice(b-start),method:"exact_raw_offsets"};
  };
  const original=outside(before);if(!original)wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Exact original body outside table unavailable; no write.");
  let attempted=false,verified=0;
  try{
    for(const c of plan.changes){const cell=table.Cell(c.r+1,c.c+1),text=wpsConnectorMember(cell.Range,"Text");if(typeof text!=="string"||text.replace(/\r?\x07$/,"").replace(/\r$/,"")!==c.expected)throw Error("Native cell changed before write.");attempted=true;cell.Range.Text=c.value;const after=wpsConnectorMember(cell.Range,"Text");if(typeof after!=="string"||after.replace(/\r?\x07$/,"").replace(/\r$/,"")!==c.value)throw Error("Native table cell write did not verify.");verified++;}
    const after=wpsConnectorWppStrictDocumentSnapshot(),allAfter=snapshots(),now=outside(after),expected=allBefore.map((v,i)=>i===plan.index-1?plan.after:v);
    const [a,b]=before.bounds[plan.index-1],[aa,bb]=after.bounds[plan.index-1]||[],delta=bb-b;
    const boundsOk=aa===a&&after.bounds.length===before.bounds.length&&before.bounds.every(([s,e],i)=>i===plan.index-1||JSON.stringify(after.bounds[i])===JSON.stringify(i<plan.index-1?[s,e]:[s+delta,e+delta]));
    const bodyPreserved=!!now&&original.prefix===now.prefix&&original.suffix===now.suffix,valuesVerified=JSON.stringify(allAfter)===JSON.stringify(expected);
    const ok=boundsOk&&bodyPreserved&&valuesVerified;
    return {host:"wpp",tableIndex:plan.index,status:ok?"completed":"stopped",blocksOk:ok,verification:{ok,status:ok?"passed":"mismatch",changedCells:plan.changes.length,verifiedChangedCells:verified,allCellsAndOtherTablesVerified:valuesVerified,originalTextOutsideTablePreserved:bodyPreserved,tableLocationsVerified:boundsOk,fullRunStyleCoverage:false},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"TABLE_VALUE_WRITE_UNVERIFIED",possiblyApplied:attempted,replay:false}}:{})};
  }catch(error){return {host:"wpp",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown",verifiedChangedCells:verified},failure:{code:"TABLE_VALUE_WRITE_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
}
// Structural inserts use the native before-row/column Add methods only. No selection,
 // deletes, rewrites, retries or guessed append. Verify each individual insertion.
function wpsConnectorWppInsertTableAxesVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=core.verifiedTableInsertAxesPlan(input,"wpp");
  if(input.operationScope?.mode==="selection")wpsConnectorFail("PLAN_SCOPE_MISMATCH","Exact table scope required.");
  const rev=wpsConnectorWppRevisionState();if(rev.trackChangesState||rev.revisionCount!==0)wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","No tracked changes/revisions.");
  const before=wpsConnectorWppStrictDocumentSnapshot(),doc=before.model.document,target=plan.index-1;
  if(!before.bounds[target])wpsConnectorFail("PLAN_TABLE_TARGET_INVALID","Exact table missing.");
  if(before.bounds.some(([a,b],i)=>i&&a<before.bounds[i-1][1]))wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Nested or overlapping native table ranges; no write.");
  const inventory=()=>{const n=Number(wpsConnectorMember(doc.Tables,"Count"));if(!Number.isInteger(n)||n<1||n>50)wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Native table inventory unavailable.");
    const values=Array.from({length:n},(_,i)=>wpsConnectorWppStrictTableValues(doc.Tables.Item(i+1)).values);
    if(values.reduce((a,v)=>a+v.length*v[0].length,0)>5000)wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Table inventory exceeds proof budget.");return values;};
  const originals=inventory(),table=doc.Tables.Item(plan.index);
  if(JSON.stringify(originals[target])!==JSON.stringify(plan.before))wpsConnectorFail("PLAN_TABLE_TARGET_CHANGED","Exact table baseline differs; no write.");
  if(!core.verifiedTableAxisXml(wpsConnectorWppTableOoxml(table)?.xml,plan.before))wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Single plain unmerged native table XML required; no write.");
  const outside=snapshot=>{
    const [a,b]=snapshot.bounds[target]||[],start=snapshot.model.contentStart,end=Number(wpsConnectorMember(snapshot.model.content,"End"));
    if(!Number.isInteger(a)||!Number.isInteger(b)||!Number.isInteger(start)||!Number.isInteger(end)||a<start||b<=a||b>end||typeof doc.Range!=="function")return null;
    const read=(x,y)=>{const r=doc.Range(x,y),v=wpsConnectorMember(r,"Text");return Number(wpsConnectorMember(r,"Start"))===x&&Number(wpsConnectorMember(r,"End"))===y&&typeof v==="string"?v:null;};
    let prefix=null,suffix=null;try{prefix=read(start,a);suffix=read(b,end);}catch{}
    if(prefix!==null&&suffix!==null)return {prefix,suffix,method:"native_ranges"};
    if(end-start!==snapshot.raw.length)return null;
    return {prefix:snapshot.raw.slice(0,a-start),suffix:snapshot.raw.slice(b-start),method:"exact_raw_offsets"};
  };
  const original=outside(before);if(!original)wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Exact outside-body boundaries unavailable; no write.");
  const axes=t=>plan.axis==="row"?t.Rows:t.Columns;
  const ref=axes(table);if(!ref||typeof ref.Item!=="function"||typeof ref.Add!=="function"||!ref.Item(plan.slot+1))wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Native before-position insert unavailable; no write.");
  let attempted=false,verified=0,last=null;
  try{
    for(let k=1;k<=plan.count;k++){
      const current=doc.Tables.Item(plan.index),collection=axes(current),anchor=collection.Item(plan.slot+1);
      if(!anchor||typeof collection.Add!=="function")throw Error("Native insertion anchor unavailable.");
      attempted=true;collection.Add(anchor);
      const snapshot=wpsConnectorWppStrictDocumentSnapshot(),now=outside(snapshot),all=inventory(),expected=plan.withCount(k);
      const [a,b]=before.bounds[target],[aa,bb]=snapshot.bounds[target]||[],delta=bb-b;
      const boundsOk=aa===a&&Number.isInteger(delta)&&delta>0&&snapshot.bounds.length===before.bounds.length&&before.bounds.every(([x,y],i)=>i===target||JSON.stringify(snapshot.bounds[i])===JSON.stringify(i<target?[x,y]:[x+delta,y+delta]));
      const valuesOk=JSON.stringify(all)===JSON.stringify(originals.map((v,i)=>i===target?expected:v));
      const outsideOk=!!now&&original.method===now.method&&original.prefix===now.prefix&&original.suffix===now.suffix;
      const plainXml=core.verifiedTableAxisXml(wpsConnectorWppTableOoxml(doc.Tables.Item(plan.index))?.xml,expected);
      last={tableLocationsVerified:boundsOk,allCellsAndOtherTablesVerified:valuesOk,originalTextOutsideTablePreserved:outsideOk,rectangularXmlVerified:plainXml,boundaryProof:original.method};
      if(!boundsOk||!valuesOk||!outsideOk||!plainXml)return {host:"wpp",tableIndex:plan.index,status:"stopped",blocksOk:false,verification:{ok:false,status:"mismatch",verifiedInsertions:verified,...last},failure:{code:"TABLE_AXIS_INSERT_UNVERIFIED",possiblyApplied:true,replay:false},timings:{totalMs:Date.now()-began}};
      verified++;
    }
    return {host:"wpp",tableIndex:plan.index,status:"completed",blocksOk:true,verification:{ok:true,status:"passed",axis:plan.axis,insertIndex:plan.slot+1,insertedCount:verified,rowCount:plan.after.length,columnCount:plan.after[0].length,blankCellsVerified:plan.count*(plan.axis==="row"?plan.after[0].length:plan.after.length),...last,fullRunStyleCoverage:false},timings:{totalMs:Date.now()-began}};
  }catch(error){return {host:"wpp",tableIndex:plan.index,status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown",verifiedInsertions:verified,...last},failure:{code:"TABLE_AXIS_INSERT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
}
function wpsConnectorWppPhysicalWidthSnapshot(table,baseline){
  const widths=[],rowAlignments=[],nativeCellBounds=[],setWidthSupport=[];
  for(let r=1;r<=baseline.rows;r++){
    const row=table.Rows.Item(r),cells=wpsConnectorMember(row,"Cells"),count=Number(wpsConnectorMember(cells,"Count")),alignment=wpsConnectorMember(row,"Alignment");
    if(count!==baseline.cols||typeof cells?.Item!=="function")wpsConnectorFail("PLAN_TABLE_WIDTH_PHYSICAL_UNAVAILABLE","Native physical row cell count differs or is unreadable; no width mutation.",{row:r,count,expected:baseline.cols});
    rowAlignments.push(alignment??null);const nativeRow=[],bounds=[];
    for(let c=1;c<=baseline.cols;c++){
      const cell=cells.Item(c),range=wpsConnectorMember(cell,"Range"),logical=baseline.cells.find(v=>v.row===r&&v.column===c)?.range;
      const a=Number(wpsConnectorMember(range,"Start")),b=Number(wpsConnectorMember(range,"End")),la=Number(wpsConnectorMember(logical,"Start")),lb=Number(wpsConnectorMember(logical,"End")),w=wpsConnectorMember(cell,"Width");
      const last=nativeCellBounds.at(-1)?.at(-1),previous=bounds.at(-1)||last;
      if(!Number.isInteger(a)||!Number.isInteger(b)||a>=b||a!==la||b!==lb||previous&&a<previous[1]||typeof w!=="number"||!Number.isFinite(w)||w<=0||w>1000)wpsConnectorFail("PLAN_TABLE_WIDTH_PHYSICAL_UNAVAILABLE","Physical cell native range identity/width unavailable, overlapping or different from the exact logical matrix.",{row:r,column:c});
      nativeRow.push(w);bounds.push([a,b]);setWidthSupport.push(typeof cell.SetWidth==="function");
    }
    widths.push(nativeRow);nativeCellBounds.push(bounds);
  }
  const allowAutoFit=wpsConnectorMember(table,"AllowAutoFit"),preferredWidth=wpsConnectorMember(table,"PreferredWidth"),preferredWidthType=wpsConnectorMember(table,"PreferredWidthType");
  return {widths,rowAlignments,nativeCellBounds,canSetWidth:setWidthSupport.every(Boolean),allowAutoFit,preferredWidth,preferredWidthType};
}
function wpsConnectorWppWidthOnlyProof(table,baseline,requested){
  return globalThis.ConnectorIncremental.verifiedWppWidthXml(wpsConnectorWppTableOoxml(table)?.xml,baseline.values,requested);
}
function wpsConnectorWppWidthPublicXml(proof){const {widthIndependent,tailIndependent,...details}=proof;return details;}
function wpsConnectorWppInspectTableWidthsVerified(input={}){
  const index=input.tableIndex;if(!Number.isInteger(index)||index<1||index>50)wpsConnectorFail("PLAN_TABLE_TARGET_INVALID","Explicit one-based tableIndex required.");
  const before=wpsConnectorWppStrictDocumentSnapshot(),table=before.model.document.Tables.Item(index);
  if(!table||!before.bounds[index-1])wpsConnectorFail("PLAN_TABLE_TARGET_INVALID","Exact native table missing.");
  const baseline=wpsConnectorWppStrictTableValues(table),physical=wpsConnectorWppPhysicalWidthSnapshot(table,baseline),xml=wpsConnectorWppWidthOnlyProof(table,baseline);
  const range=wpsConnectorMember(table,"Range"),probe=(owner,key)=>{try{const value=owner?.[key];return {available:value!==undefined&&value!==null,type:typeof value};}catch{return {available:false,type:"unreadable"};}},row=table.Rows.Item(1);
  const nativeCapabilities={rowAlignment:probe(row,"Alignment"),rowsAlignment:probe(table.Rows,"Alignment"),rowSetLeftIndent:probe(row,"SetLeftIndent"),rowsSetLeftIndent:probe(table.Rows,"SetLeftIndent"),cellSetWidth:probe(table.Cell(1,1),"SetWidth"),rangeInsertXML:probe(range,"InsertXML"),rangeFormattedText:probe(range,"FormattedText"),rangeInsertFile:probe(range,"InsertFile"),rangeWordOpenXML:probe(range,"WordOpenXML")};
  return {host:"wpp",tableIndex:index,rows:baseline.rows,columns:baseline.cols,...physical,nativeCapabilities,xml:wpsConnectorWppWidthPublicXml(xml),repairEligible:xml.physical===true&&physical.rowAlignments.every(v=>v===0)&&physical.canSetWidth&&[false,0].includes(physical.allowAutoFit)&&physical.preferredWidthType===3,verification:{ok:true,status:"passed",scope:"read_only_native_physical_widths"}};
}
function wpsConnectorWppSetTableAlignmentVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,index=input.tableIndex,requested={left:0,center:1,right:2}[input.alignment];
  const expected=core.verifiedTableMatrix(input.expectedValues,input.expectedValuesJson),method=input.alignmentMethod??"aggregate";
  if(!["aggregate","individualRows"].includes(method)||!Number.isInteger(index)||index<1||index>50||requested===undefined||input.confirmAlignmentChange!==true||input.operationScope?.mode==="selection"||!Array.isArray(input.expectedRowAlignments)||input.expectedRowAlignments.length!==expected.length||input.expectedRowAlignments.some(v=>![0,1,2].includes(v))||!Array.isArray(input.expectedNativeWidths)||input.expectedNativeWidths.length!==expected.length||input.expectedNativeWidths.some((row,i)=>!Array.isArray(row)||row.length!==expected[i].length||row.some(v=>typeof v!=="number"||!Number.isFinite(v)||v<=0||v>1000)))wpsConnectorFail("PLAN_TABLE_ALIGNMENT_ARGUMENT","Explicit table, exact full current matrix/physical widths/row alignments and alignment-change confirmation required.");
  const rev=wpsConnectorWppRevisionState();if(rev.trackChangesState||rev.revisionCount!==0)wpsConnectorFail("PLAN_TABLE_ALIGNMENT_UNAVAILABLE","Alignment change requires no tracked changes/revisions.");
  const before=wpsConnectorWppStrictDocumentSnapshot(),table=before.model.document.Tables.Item(index);
  if(!table||!before.bounds[index-1])wpsConnectorFail("PLAN_TABLE_TARGET_INVALID","Exact table missing.");
  const baseline=wpsConnectorWppStrictTableValues(table),old=wpsConnectorWppPhysicalWidthSnapshot(table,baseline),shape=wpsConnectorWppWidthOnlyProof(table,baseline),xml=core.verifiedWppAlignmentXml(wpsConnectorWppTableOoxml(table)?.xml);
  const same=(a,b)=>typeof a==="number"&&Number.isFinite(a)&&typeof b==="number"&&Number.isFinite(b)&&Math.abs(a-b)<=0.1;
  if(!shape.physical||!xml.available||JSON.stringify(baseline.values)!==JSON.stringify(expected)||JSON.stringify(old.rowAlignments)!==JSON.stringify(input.expectedRowAlignments)||!old.widths.every((row,r)=>row.every((w,c)=>same(w,input.expectedNativeWidths[r][c])))||method==="aggregate"&&![0,1,2].includes(wpsConnectorMember(table.Rows,"Alignment"))||method==="individualRows"&&(xml.ambiguous||!old.rowAlignments.every(v=>[0,1,2].includes(v))))wpsConnectorFail("PLAN_TABLE_ALIGNMENT_UNAVAILABLE","Exact current physical shape, width/alignment baseline or selected native alignment route unavailable; no write.");
  if(method==="individualRows"){
    // Explicitly different native operation, never automatic fallback from
    // aggregate. Every individual row is a small verified checkpoint.
    const oldInline=wpsConnectorWppStrictInlineImages(before.model.document).images,oldFloating=wpsConnectorMember(before.model.document.Shapes,"Count");
    if(!Number.isInteger(oldFloating)||oldFloating<0)wpsConnectorFail("PLAN_TABLE_ALIGNMENT_UNAVAILABLE","Complete floating image inventory count unavailable; no write.");
    const oldOtherTables=before.bounds.map((_,i)=>i===index-1?null:wpsConnectorWppTableOoxml(before.model.document.Tables.Item(i+1))?.xml??null);
    if(oldOtherTables.some((v,i)=>i!==index-1&&typeof v!=="string"))wpsConnectorFail("PLAN_TABLE_ALIGNMENT_UNAVAILABLE","Other table XML unavailable for preservation proof; no write.");
    const oldMainXml=core.verifiedWppMainDocumentAlignmentXml(wpsConnectorSafeGet(before.model.document,"WordOpenXML"),index,before.bounds.length);
    const planned=old.rowAlignments.slice(),steps=[],allowedValues={0:["left","start"],1:["center"],2:["right","end"]};
    let attempted=false,latest=null;
    const verifyStep=()=>{
      const after=wpsConnectorWppStrictDocumentSnapshot(),fresh=after.model.document.Tables.Item(index),values=wpsConnectorWppStrictTableValues(fresh),native=wpsConnectorWppPhysicalWidthSnapshot(fresh,values),post=core.verifiedWppAlignmentXml(wpsConnectorWppTableOoxml(fresh)?.xml);
      const originalTextAndTablesPreserved=before.raw===after.raw&&before.count===after.count&&JSON.stringify(before.bounds)===JSON.stringify(after.bounds)&&JSON.stringify(values.values)===JSON.stringify(expected);
      const physicalWidthsPreserved=native.widths.every((row,r)=>row.every((w,c)=>same(w,old.widths[r][c])))&&JSON.stringify(old.nativeCellBounds)===JSON.stringify(native.nativeCellBounds)&&same(native.preferredWidth,old.preferredWidth)&&native.preferredWidthType===old.preferredWidthType&&native.allowAutoFit===old.allowAutoFit;
      const alignmentVerified=JSON.stringify(native.rowAlignments)===JSON.stringify(planned),xmlAlignmentCompatible=post.available&&!post.ambiguous&&post.effectiveRowAlignments.length===planned.length&&post.effectiveRowAlignments.every((v,i)=>v===null||allowedValues[planned[i]].includes(v));
      const nonAlignmentXmlPreserved=post.available&&post.independent===xml.independent,otherTablesXmlPreserved=after.bounds.length===oldOtherTables.length&&oldOtherTables.every((v,i)=>i===index-1||v===wpsConnectorWppTableOoxml(after.model.document.Tables.Item(i+1))?.xml);
      const imagesPreserved=JSON.stringify(oldInline)===JSON.stringify(wpsConnectorWppStrictInlineImages(after.model.document).images)&&wpsConnectorMember(after.model.document.Shapes,"Count")===oldFloating;
      const nextMainXml=oldMainXml.available?core.verifiedWppMainDocumentAlignmentXml(wpsConnectorSafeGet(after.model.document,"WordOpenXML"),index,after.bounds.length):{available:false};
      const mainDocumentXmlPreserved=oldMainXml.available?nextMainXml.available&&nextMainXml.independent===oldMainXml.independent:null;
      const ok=originalTextAndTablesPreserved&&physicalWidthsPreserved&&alignmentVerified&&xmlAlignmentCompatible&&nonAlignmentXmlPreserved&&otherTablesXmlPreserved&&imagesPreserved&&mainDocumentXmlPreserved!==false;
      return {ok,originalTextAndTablesPreserved,physicalWidthsPreserved,alignmentVerified,xmlAlignmentCompatible,nonAlignmentXmlPreserved,otherTablesXmlPreserved,imagesPreserved,mainDocumentXmlAvailable:oldMainXml.available,mainDocumentXmlPreserved,explicitXmlAlignment:post.alignment??null,native};
    };
    try{
      for(let r=0;r<planned.length;r++){
        if(planned[r]===requested)continue;
        const current=table.Rows.Item(r+1);if(wpsConnectorMember(current,"Alignment")!==planned[r])throw Error("Native row alignment changed since previous proof.");
        attempted=true;current.Alignment=requested;planned[r]=requested;latest=verifyStep();
        steps.push({row:r+1,requested,actual:latest.native.rowAlignments[r],verified:latest.ok});
        if(!latest.ok)return {host:"wpp",tableIndex:index,alignmentMethod:method,status:"stopped",blocksOk:false,changed:attempted,steps,verification:{...latest,status:"mismatch"},failure:{code:"TABLE_ALIGNMENT_UNVERIFIED",possiblyApplied:true,replay:false,message:"Individual native Row.Alignment was ignored or control proof changed; stop before remaining rows."},timings:{totalMs:Date.now()-began}};
      }
      latest=latest||verifyStep();const all=latest.ok&&latest.native.rowAlignments.every(v=>v===requested);
      return {host:"wpp",tableIndex:index,alignmentMethod:method,status:all?"completed":"stopped",blocksOk:all,changed:attempted,steps,verification:{...latest,ok:all,status:all?"passed":"mismatch"},...(!all?{failure:{code:"TABLE_ALIGNMENT_UNVERIFIED",possiblyApplied:attempted,replay:false}}:{}),timings:{totalMs:Date.now()-began}};
    }catch(e){return {host:"wpp",tableIndex:index,alignmentMethod:method,status:"stopped",blocksOk:false,changed:attempted,steps,verification:{ok:false,status:"unknown"},failure:{code:"TABLE_ALIGNMENT_UNVERIFIED",message:e.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
  }
  let attempted=false;
  try{
    if(old.rowAlignments.some(v=>v!==requested)){attempted=true;table.Rows.Alignment=requested;}
    const after=wpsConnectorWppStrictDocumentSnapshot(),fresh=after.model.document.Tables.Item(index),actual=wpsConnectorWppStrictTableValues(fresh),native=wpsConnectorWppPhysicalWidthSnapshot(fresh,actual),post=core.verifiedWppAlignmentXml(wpsConnectorWppTableOoxml(fresh)?.xml);
    const bodyPreserved=before.raw===after.raw&&before.count===after.count&&JSON.stringify(before.bounds)===JSON.stringify(after.bounds)&&JSON.stringify(actual.values)===JSON.stringify(expected);
    const widthsPreserved=native.widths.every((row,r)=>row.every((w,c)=>same(w,old.widths[r][c])))&&JSON.stringify(old.nativeCellBounds)===JSON.stringify(native.nativeCellBounds)&&same(native.preferredWidth,old.preferredWidth)&&native.preferredWidthType===old.preferredWidthType&&native.allowAutoFit===old.allowAutoFit;
    const alignmentVerified=native.rowAlignments.every(v=>v===requested)&&wpsConnectorMember(fresh.Rows,"Alignment")===requested;
    const allowedXml={left:["left","start"],center:["center"],right:["right","end"]}[input.alignment],xmlAlignmentCompatible=post.available&&post.alignment.every(v=>allowedXml.includes(v));
    const nonAlignmentXmlPreserved=post.available&&post.independent===xml.independent;
    const ok=bodyPreserved&&widthsPreserved&&alignmentVerified&&xmlAlignmentCompatible&&nonAlignmentXmlPreserved;
    return {host:"wpp",tableIndex:index,status:ok?"completed":"stopped",blocksOk:ok,changed:attempted,verification:{ok,status:ok?"passed":"mismatch",originalTextAndTablesPreserved:bodyPreserved,physicalWidthsPreserved:widthsPreserved,alignmentVerified,nonAlignmentXmlPreserved,xmlAlignmentCompatible,explicitXmlAlignment:post.alignment??null,native},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"TABLE_ALIGNMENT_UNVERIFIED",possiblyApplied:attempted,replay:false}}:{})};
  }catch(e){return {host:"wpp",tableIndex:index,status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"TABLE_ALIGNMENT_UNVERIFIED",message:e.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
}
function wpsConnectorWppRepairTableWidthsVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=core.verifiedTableStylePlan({tableIndex:input.tableIndex,expectedValues:input.expectedValues,expectedValuesJson:input.expectedValuesJson,format:{columnWidths:input.columnWidths}},"wpp");
  if(input.confirmWidthRepair!==true||input.operationScope?.mode==="selection"||!Array.isArray(input.expectedNativeWidths)||input.expectedNativeWidths.length!==plan.expectedValues.length||input.expectedNativeWidths.some((row,i)=>!Array.isArray(row)||row.length!==plan.expectedValues[i].length||row.some(v=>typeof v!=="number"||!Number.isFinite(v)||v<=0||v>1000)))wpsConnectorFail("PLAN_TABLE_WIDTH_REPAIR_ARGUMENT","Explicit width-only repair confirmation, complete old physical widths and exact matrix required.");
  const rev=wpsConnectorWppRevisionState();if(rev.trackChangesState||rev.revisionCount!==0)wpsConnectorFail("PLAN_TABLE_LAYOUT_UNVERIFIABLE","Width-only repair requires no tracked changes/revisions.");
  const before=wpsConnectorWppStrictDocumentSnapshot(),table=before.model.document.Tables.Item(plan.index),baseline=wpsConnectorWppStrictTableValues(table);
  if(!before.bounds[plan.index-1]||JSON.stringify(baseline.values)!==JSON.stringify(plan.expectedValues))wpsConnectorFail("PLAN_TABLE_TARGET_CHANGED","Exact native table matrix changed; no write.");
  const old=wpsConnectorWppPhysicalWidthSnapshot(table,baseline),xml=wpsConnectorWppWidthOnlyProof(table,baseline),same=(a,b)=>typeof a==="number"&&Number.isFinite(a)&&Math.abs(a-b)<=0.1,close=(a,b)=>typeof a==="number"&&Number.isFinite(a)&&Math.abs(a-b)<=1;
  if(!xml.physical||!old.canSetWidth||!old.rowAlignments.every(v=>v===0)||![false,0].includes(old.allowAutoFit)||old.preferredWidthType!==3||!old.widths.every((row,r)=>row.every((w,c)=>same(w,input.expectedNativeWidths[r][c]))))wpsConnectorFail("PLAN_TABLE_WIDTH_REPAIR_UNAVAILABLE","Physical shape, left alignment, disabled autofit, points, SetWidth capability or complete expected width baseline unavailable; no write.",{physical:old,xml:wpsConnectorWppWidthPublicXml(xml)});
  const requested=plan.format.columnWidths,total=requested.reduce((a,b)=>a+b,0),state=old.widths.map(r=>r.slice()),steps=[];
  let attempted=false;
  const snapshot=()=>wpsConnectorWppPhysicalWidthSnapshot(table,wpsConnectorWppStrictTableValues(table));
  const geometryPreserved=n=>JSON.stringify(n.nativeCellBounds)===JSON.stringify(old.nativeCellBounds)&&JSON.stringify(n.rowAlignments)===JSON.stringify(old.rowAlignments)&&[false,0].includes(n.allowAutoFit)&&n.preferredWidthType===3;
  const observe=()=>{const n=snapshot();if(!geometryPreserved(n))throw Error("Native width repair changed structure/alignment/autofit.");return n;};
  try{
    // SetWidth wdAdjustNone once per physical Cell; do not touch column
    // preferred widths or Cell.Width/PreferredWidth again. Intermediate
    // unequal row grids are allowed only while each changed cell is proved.
    for(let r=0;r<baseline.rows;r++){
      for(let c=0;c<baseline.cols;c++){
        if(close(state[r][c],requested[c]))continue;
        const cell=table.Rows.Item(r+1).Cells.Item(c+1);attempted=true;cell.SetWidth(requested[c],0);
        const row=table.Rows.Item(r+1),nativeCells=row.Cells;
        if(Number(wpsConnectorMember(nativeCells,"Count"))!==baseline.cols||wpsConnectorMember(row,"Alignment")!==0)throw Error("Physical row count/alignment changed.");
        const rowWidths=Array.from({length:baseline.cols},(_,cc)=>{const cell=nativeCells.Item(cc+1),range=cell.Range,a=Number(wpsConnectorMember(range,"Start")),b=Number(wpsConnectorMember(range,"End")),expected=old.nativeCellBounds[r][cc];if(a!==expected[0]||b!==expected[1])throw Error("Physical row cell identity changed.");return wpsConnectorMember(cell,"Width");});
        const actual=rowWidths[c],stable=rowWidths.every((v,cc)=>cc===c||same(v,state[r][cc]));
        steps.push({row:r+1,column:c+1,requested:requested[c],actual,otherRowCellWidthsPreserved:stable});
        if(!close(actual,requested[c])||!stable)throw Error("Cell.SetWidth ignored or altered non-target cell widths; stop before remaining changes.");
        state[r][c]=actual;
      }
      const checkpoint=observe();
      if(!checkpoint.widths.every((row,rr)=>row.every((v,cc)=>same(v,state[rr][cc]))))throw Error("Native row checkpoint altered other physical rows; stop before remaining changes.");
    }
    // Only after actual physical widths agree, synchronize the table's
    // preferred total if needed. It must not rescale the proven cell grid.
    let n=observe();
    if(!close(n.preferredWidth,total)){attempted=true;table.PreferredWidth=total;n=observe();}
    const after=wpsConnectorWppStrictDocumentSnapshot(),actual=wpsConnectorWppStrictTableValues(after.model.document.Tables.Item(plan.index)),post=wpsConnectorWppWidthOnlyProof(after.model.document.Tables.Item(plan.index),actual,requested);
    const otherUnchanged=before.raw===after.raw&&before.count===after.count&&JSON.stringify(before.bounds)===JSON.stringify(after.bounds)&&JSON.stringify(actual.values)===JSON.stringify(plan.expectedValues);
    const widthsVerified=n.widths.every(row=>row.every((w,c)=>close(w,requested[c])))&&close(n.preferredWidth,total),xmlOtherUnchanged=core.verifiedWppWidthPreservation(xml,post);
    const ok=widthsVerified&&otherUnchanged&&post.ok&&xmlOtherUnchanged&&geometryPreserved(n);
    return {host:"wpp",tableIndex:plan.index,status:ok?"completed":"stopped",blocksOk:ok,steps,verification:{ok,status:ok?"passed":"mismatch",widthsVerified,originalTextAndTablesPreserved:otherUnchanged,nonWidthXmlPreserved:xmlOtherUnchanged,native:n,xml:wpsConnectorWppWidthPublicXml(post)},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"TABLE_WIDTH_REPAIR_UNVERIFIED",possiblyApplied:attempted,replay:false}}:{})};
  }catch(error){let current=null;try{current=observe();}catch{}return {host:"wpp",tableIndex:plan.index,status:"stopped",blocksOk:false,steps,verification:{ok:false,status:"unknown",current},failure:{code:"TABLE_WIDTH_REPAIR_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
}
function wpsConnectorWppStrictReportLayout(table,baseline,plan){
  const core=globalThis.ConnectorIncremental,f=plan.format,xml=wpsConnectorWppTableOoxml(table);
  const proof=core.verifiedTableLayoutXml(xml?.xml,plan,true);
  if(!proof.ok)wpsConnectorFail("PLAN_TABLE_LAYOUT_UNVERIFIABLE","Native single rectangular table OOXML baseline unavailable or merged; no write.",{proof});
  const checks=[],actions=[],field=(owner,key,value,compare=(a,b)=>a===b)=>{
    const old=wpsConnectorMember(owner,key);if(!owner||old===undefined||old===null||old==="")wpsConnectorFail("PLAN_TABLE_LAYOUT_UNVERIFIABLE","Requested native table layout property unavailable.",{field:key});
    if(!compare(old,value))actions.push(()=>{owner[key]=value});checks.push(()=>{const actual=wpsConnectorMember(owner,key);return {field:key,expected:value,actual,ok:compare(actual,value)}});
  };
  const number=(a,b)=>typeof a==="number"&&Number.isFinite(a)&&Math.abs(a-b)<=1;
  const bool=(a,b)=>[true,-1,1].includes(a)===b&&[true,false,-1,1,0].includes(a);
  if(f.columnWidths){
    const total=f.columnWidths.reduce((a,b)=>a+b,0),physical=wpsConnectorWppPhysicalWidthSnapshot(table,baseline);
    if(!physical.canSetWidth||!physical.rowAlignments.every(v=>v===0)||![true,false,0,1,-1].includes(physical.allowAutoFit)||![0,1,2,3].includes(physical.preferredWidthType))wpsConnectorFail("PLAN_TABLE_WIDTH_REPAIR_UNAVAILABLE","Native physical SetWidth and exact left-aligned table required; no formatting written.");
    actions.push(()=>{
      if(![false,0].includes(wpsConnectorMember(table,"AllowAutoFit"))){if(typeof table.AutoFitBehavior==="function")table.AutoFitBehavior(0);else table.AllowAutoFit=false;}
      if(wpsConnectorMember(table,"PreferredWidthType")!==3)table.PreferredWidthType=3;
      const fixed=wpsConnectorWppPhysicalWidthSnapshot(table,baseline);
      if(![false,0].includes(fixed.allowAutoFit)||fixed.preferredWidthType!==3)wpsConnectorFail("TABLE_WIDTH_REPAIR_UNVERIFIED","Native fixed/points mode not confirmed; do not replay.");
      const result=wpsConnectorWppRepairTableWidthsVerified({tableIndex:plan.index,expectedValues:baseline.values,expectedNativeWidths:fixed.widths,columnWidths:f.columnWidths,confirmWidthRepair:true});
      if(!result.blocksOk)wpsConnectorFail("TABLE_WIDTH_REPAIR_UNVERIFIED",result.failure?.message||"Native width-only repair did not verify; no remaining table formatting applied.",{widthRepair:result});
    });
    checks.push(()=>{const n=wpsConnectorWppPhysicalWidthSnapshot(table,baseline),ok=n.widths.every(row=>row.every((v,c)=>number(v,f.columnWidths[c])))&&number(n.preferredWidth,total)&&[false,0].includes(n.allowAutoFit)&&n.preferredWidthType===3;return {field:"physicalTableWidths",expected:f.columnWidths,actual:n,ok};});
  }
  if(f.border){
    const color=wpsConnectorColorValue(f.border.color),width=wpsConnectorWppBorderLineWidth(f.border.width);
    const edges=[-1,-2,-3,-4,...(baseline.rows>1?[-5]:[]),...(baseline.cols>1?[-6]:[])];
    for(const edge of edges){const border=table.Borders.Item(edge);field(border,"LineStyle",1,number);field(border,"LineWidth",width,number);field(border,"Color",color,number);}
  }
  if(f.headerFillColor)for(const c of baseline.cells.filter(x=>x.row===1))field(wpsConnectorMember(c.range,"Shading"),"BackgroundPatternColor",wpsConnectorColorValue(f.headerFillColor),number);
  if(f.cellPadding){
    for(const [edge,property] of [["top","TopPadding"],["bottom","BottomPadding"],["left","LeftPadding"],["right","RightPadding"]]){
      field(table,property,f.cellPadding[edge],number);
      for(const c of baseline.cells)field(table.Cell(c.row,c.column),property,f.cellPadding[edge],number);
    }
  }
  if(f.rowHeights)for(let r=0;r<f.rowHeights.length;r++){
    const row=table.Rows.Item(r+1),item=f.rowHeights[r],rule=item.rule==="exactly"?2:1;
    const oldRule=wpsConnectorMember(row,"HeightRule"),oldHeight=wpsConnectorMember(row,"Height");
    if(![0,1,2].includes(oldRule)||typeof oldHeight!=="number"||!Number.isFinite(oldHeight))wpsConnectorFail("PLAN_TABLE_LAYOUT_UNVERIFIABLE","Native row height/rule unavailable; no write.",{row:r+1});
    // Setting Height can reset HeightRule. Set the rule last (or use native SetHeight).
    actions.push(()=>{if(typeof row.SetHeight==="function")row.SetHeight(item.height,rule);else{row.Height=item.height;row.HeightRule=rule;}});
    checks.push(()=>{const height=wpsConnectorMember(row,"Height"),actualRule=wpsConnectorMember(row,"HeightRule");return {field:"rowHeight",row:r+1,expected:item,actual:{height,rule:actualRule},ok:actualRule===rule&&typeof height==="number"&&Number.isFinite(height)&&(rule===2?number(height,item.height):height>=item.height-1)};});
  }
  if(f.headerRowCount!==undefined)for(let r=0;r<baseline.rows;r++)field(table.Rows.Item(r+1),"HeadingFormat",r<f.headerRowCount,bool);
  return {apply:()=>{for(const action of actions)action();},verify:()=>{const native=checks.map(fn=>fn()),fresh=wpsConnectorWppTableOoxml(table),xmlProof=core.verifiedTableLayoutXml(fresh?.xml,plan,false,true);return {ok:native.every(x=>x.ok)&&xmlProof.ok,native,xml:xmlProof};}};
}
function wpsConnectorWppFormatTableCellsVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=core.verifiedTableTargetStylePlan(input,"wpp");
  const rev=wpsConnectorWppRevisionState();if(rev.trackChangesState||rev.revisionCount!==0)wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Cell formatting requires no tracked changes/revisions.");
  const allFields={fontSize:11,bold:false,italic:false,alignment:"left"};
  const inspect=()=>{
    const snapshot=wpsConnectorWppStrictDocumentSnapshot(),table=snapshot.model.document.Tables.Item(plan.index);
    if(!table||!snapshot.bounds[plan.index-1])wpsConnectorFail("PLAN_TABLE_TARGET_INVALID","Exact native table missing.");
    const baseline=wpsConnectorWppStrictTableValues(table),[start,end]=snapshot.bounds[plan.index-1];
    if(JSON.stringify(baseline.values)!==JSON.stringify(plan.expectedValues))wpsConnectorFail("PLAN_TABLE_TARGET_CHANGED","Full table baseline differs; no write.");
    const xml=core.verifiedTableTargetXml(wpsConnectorWppTableOoxml(table)?.xml,plan);
    const prepared=plan.positions.map(({r,c})=>{
      const cell=baseline.cells.find(x=>x.row===r+1&&x.column===c+1),range=cell?.range,a=Number(wpsConnectorMember(range,"Start")),b=Number(wpsConnectorMember(range,"End"));
      if(!range||!Number.isInteger(a)||!Number.isInteger(b)||a<start||b>end||a>=b)wpsConnectorFail("PLAN_TABLE_FORMAT_UNVERIFIABLE","Native cell boundary unavailable.");
      return {r,c,range,a,b,actual:wpsConnectorWppStrictParagraphFields(range,allFields)};
    });
    for(let i=0;i<prepared.length;i++)for(let j=0;j<i;j++)if(prepared[i].a<prepared[j].b&&prepared[j].a<prepared[i].b)wpsConnectorFail("PLAN_TABLE_FORMAT_UNVERIFIABLE","Overlapping native cell ranges.");
    return {snapshot,xml,prepared};
  };
  const before=inspect();let attempted=false;
  try{
    const font={...plan.format};delete font.alignment;const paragraph=plan.format.alignment===undefined?{}:{alignment:plan.format.alignment};
    for(const item of before.prepared){
      if(core.verifiedParagraphFormatsMatch(plan.format,item.actual))continue;
      attempted=true;const a=wpsConnectorWppApplyFontFormatToRange(item.range,font),b=wpsConnectorWppApplyParagraphFormatToRange(item.range,paragraph);
      if(a.rejected.length||b.rejected.length)throw Error("Native cell format setter rejected.");
    }
    const after=inspect(),results=after.prepared.map((item,i)=>({row:item.r+1,column:item.c+1,actual:item.actual,ok:core.verifiedParagraphFormatsMatch({...before.prepared[i].actual,...plan.format},item.actual)}));
    const originalTextAndTableStructurePreserved=before.snapshot.raw===after.snapshot.raw&&JSON.stringify(before.snapshot.bounds)===JSON.stringify(after.snapshot.bounds);
    const otherCellsAndLayoutPreserved=JSON.stringify(before.xml)===JSON.stringify(after.xml);
    const ok=results.every(x=>x.ok)&&originalTextAndTableStructurePreserved&&otherCellsAndLayoutPreserved;
    return {host:"wpp",tableIndex:plan.index,status:ok?"completed":"stopped",blocksOk:ok,changed:attempted,results,verification:{ok,status:ok?"passed":"mismatch",verifiedCells:results.filter(x=>x.ok).length,originalTextAndTableStructurePreserved,otherCellsAndLayoutPreserved},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"TABLE_CELL_FORMAT_UNVERIFIED",possiblyApplied:attempted,replay:false}}:{})};
  }catch(error){return {host:"wpp",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"TABLE_CELL_FORMAT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
}
function wpsConnectorWppFormatTableVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=core.verifiedTableStylePlan(input,"wpp");
  if(input.operationScope?.mode==="selection")wpsConnectorFail("PLAN_SCOPE_MISMATCH","Strict native table formatting requires document scope.");
  const rev=wpsConnectorWppRevisionState();if(rev.trackChangesState||rev.revisionCount!==0)wpsConnectorFail("PLAN_TABLE_VERIFY_UNAVAILABLE","Verified table formatting requires no tracked changes/revisions.");
  const before=wpsConnectorWppStrictDocumentSnapshot(),table=before.model.document.Tables.Item(plan.index);
  if(!table||!before.bounds[plan.index-1])wpsConnectorFail("PLAN_TABLE_TARGET_INVALID","Exact native table index missing.");
  const baseline=wpsConnectorWppStrictTableValues(table);
  if(JSON.stringify(baseline.values)!==JSON.stringify(plan.expectedValues))wpsConnectorFail("PLAN_TABLE_TARGET_CHANGED","Exact whole table values changed; nothing written.");
  for(const c of baseline.cells)wpsConnectorWppStrictTableStyleFields(c,core.verifiedTableCellStyle(plan.format,c.row-1,c.column-1));
  const layout=plan.advanced?wpsConnectorWppStrictReportLayout(table,baseline,plan):null;
  let attempted=false;
  try{
    attempted=true;
    // Existing native paragraph and font primitives, exact cell ranges only.
    if(layout)layout.apply();
    for(const c of baseline.cells){
      const expected=core.verifiedTableCellStyle(plan.format,c.row-1,c.column-1),font={},pf={};if(expected.fontSize!==undefined)font.fontSize=expected.fontSize;if(expected.headerBold!==undefined)font.bold=expected.headerBold;if(expected.cellAlignment!==undefined)pf.alignment=expected.cellAlignment;
      const a=wpsConnectorWppApplyFontFormatToRange(c.range,font),b=wpsConnectorWppApplyParagraphFormatToRange(c.range,pf);if(a.rejected.length||b.rejected.length)wpsConnectorFail("TABLE_FORMAT_UNVERIFIED","Native cell formatting setter rejected a field.");
    }
    const after=wpsConnectorWppStrictDocumentSnapshot(),actual=wpsConnectorWppStrictTableValues(after.model.document.Tables.Item(plan.index));
    const result=actual.cells.map(c=>{const expected=core.verifiedTableCellStyle(plan.format,c.row-1,c.column-1),a=wpsConnectorWppStrictTableStyleFields(c,expected);return {row:c.row,column:c.column,ok:core.verifiedParagraphFormatsMatch(expected,a),actual:a};});
    const unchanged=before.raw===after.raw&&JSON.stringify(before.bounds)===JSON.stringify(after.bounds)&&JSON.stringify(actual.values)===JSON.stringify(plan.expectedValues);
    const layoutVerification=layout?.verify(),ok=unchanged&&result.every(x=>x.ok)&&(!layout||layoutVerification.ok);
    return {host:"wpp",tableIndex:plan.index,status:ok?"completed":"stopped",blocksOk:ok,results:result,verification:{ok,status:ok?"passed":"mismatch",verifiedCells:result.filter(x=>x.ok).length,originalTextAndOtherTablesPreserved:unchanged,...(layout?{layout:layoutVerification}:{})},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"TABLE_FORMAT_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};
  }catch(error){return {host:"wpp",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:error.code||"TABLE_FORMAT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false,...(error.details?.widthRepair?{widthRepair:error.details.widthRepair}:{})},timings:{totalMs:Date.now()-began}};}
}
// Exact ASCII digit font formatting across authorized main document body,
// including table-cell paragraphs. Never changes text or Font.Name globally.
function wpsConnectorWppFormatTextRangesVerified(input={}){
  const began=Date.now(),fields={fontSize:"Size",bold:"Bold",italic:"Italic",underline:"Underline",fontNameAscii:"NameAscii",fontNameFarEast:"NameFarEast"},format=input.format,targets=input.targets;
  const fail=(code,message,details={})=>wpsConnectorFail(code,message,{possiblyApplied:false,replay:false,...details});
  if(input.operationScope?.mode==="selection"||!Array.isArray(targets)||!targets.length||targets.length>25||!format||typeof format!=="object"||Array.isArray(format)||!Object.keys(format).length||Object.entries(format).some(([k,v])=>!Object.hasOwn(fields,k)||(k==="fontSize"?!Number.isFinite(v)||v<6||v>72:["bold","italic","underline"].includes(k)?typeof v!=="boolean":typeof v!=="string"||!v.trim()||v!==v.trim()||v.length>100||/[\x00-\x1f]/.test(v))))fail("TEXT_FORMAT_ARGUMENT","Exact native ranges (1–25), no selection; supported explicit font size/bold/italic/underline/script font fields only.");
  const plan=targets.map(t=>{const {nativeStart:a,nativeEnd:b,expectedText:text}=t||{};if(!Number.isInteger(a)||!Number.isInteger(b)||a<0||b<=a||typeof text!=="string"||!text.length||text.length>4000||b-a!==text.length||/[\x00-\x1f\x7f]/.test(text))fail("TEXT_FORMAT_ARGUMENT","Exact nonempty native range with matching UTF-16 text length and no structural control characters required.");return {a,b,text};}).sort((a,b)=>a.a-b.a);
  if(plan.reduce((n,t)=>n+t.text.length,0)>8000||plan.some((t,i)=>i&&plan[i-1].b>t.a))fail("TEXT_FORMAT_ARGUMENT","Nonoverlapping native ranges and total <=8000 characters required.");
  const rev=wpsConnectorWppRevisionState();if(rev.trackChangesState||rev.revisionCount!==0)fail("TEXT_FORMAT_UNAVAILABLE","No active tracking or revisions allowed.");
  const before=wpsConnectorWppStrictDocumentSnapshot(),doc=before.model.document,guard=()=>!input.__wpsConnectorTarget?.documentKey||wpsConnectorScope().documentKey===input.__wpsConnectorTarget.documentKey;
  const exact=(a,b,text)=>{const range=doc.Range(a,b);if(!range||wpsConnectorMember(range,"Start")!==a||wpsConnectorMember(range,"End")!==b||wpsConnectorMember(range,"Text")!==text)throw Error("Native exact range coordinates/text differ.");return range;};
  const state=range=>{const font=wpsConnectorMember(range,"Font");if(!font)throw Error("Native font unavailable.");const result={};
    for(const k of Object.keys(format)){const raw=wpsConnectorMember(font,fields[k]);let v=raw;
      if(["bold","italic"].includes(k))v=raw===true||raw===-1||raw===1?true:raw===false||raw===0?false:null;
      if(k==="fontSize"&&(!Number.isFinite(v)||v<1||v>1000)||k==="underline"&&(!Number.isInteger(v)||v<0||v>55)||["bold","italic"].includes(k)&&typeof v!=="boolean"||k.startsWith("fontName")&&(typeof v!=="string"||!v.trim()||v==="9999999"))throw Error("Native requested field mixed or unreadable: "+k);
      result[k]=v;
    }return {font,result};};
  const pieces=[],matched=new Set();let total=0,lastEnd=-1;
  try{
    if(!guard()||typeof doc.Range!=="function")throw Error("Bound document/native Range unavailable.");
    for(let i=1;i<=before.count;i++){
      if(Date.now()-began>8000)throw Error("Native preflight budget exceeded.");
      const range=doc.Paragraphs.Item(i)?.Range,a=wpsConnectorMember(range,"Start"),b=wpsConnectorMember(range,"End");if(!Number.isInteger(a)||!Number.isInteger(b)||b<a||a<lastEnd)throw Error("Native paragraph inventory unreadable or overlapping.");lastEnd=b;
      const selected=plan.filter(t=>t.b>a&&t.a<b);if(!selected.length)continue;
      const raw=wpsConnectorMember(range,"Text");if(typeof raw!=="string"||b-a!==raw.length||raw.length>4000||selected.some(t=>t.a<a||t.b>b||raw.slice(t.a-a,t.b-a)!==t.text||matched.has(t)))throw Error("Target crosses paragraph or native text offsets are ambiguous.");
      exact(a,b,raw);total+=raw.length;if(total>12000)throw Error("Affected paragraphs exceed 12000 native characters.");
      let cursor=a;const add=(start,end,text,target)=>{if(start===end)return;const baseline=state(exact(start,end,text)).result;pieces.push({a:start,b:end,text,target,baseline});};
      for(const t of selected){add(cursor,t.a,raw.slice(cursor-a,t.a-a),false);add(t.a,t.b,t.text,true);matched.add(t);cursor=t.b;}
      add(cursor,b,raw.slice(cursor-a),false);
    }
    if(matched.size!==plan.length||!guard())throw Error("At least one target is outside exact native main body paragraph coverage.");
  }catch(e){fail("TEXT_FORMAT_PREFLIGHT_REFUSED",e.message+" Nothing written.");}
  const eq=(a,b)=>JSON.stringify(a)===JSON.stringify(b),expected=k=>k==="underline"?(format[k]?1:0):format[k],matches=value=>Object.keys(format).every(k=>k.startsWith("fontName")?String(value[k]).toLowerCase()===String(expected(k)).toLowerCase():k==="fontSize"?Math.abs(value[k]-expected(k))<=0.05:value[k]===expected(k));
  let attempted=false,verified=0,failed=null;
  try{for(const p of pieces.filter(x=>x.target)){
      if(!guard())throw Error("Bound document changed.");const {font,result}=state(exact(p.a,p.b,p.text));if(!eq(result,p.baseline))throw Error("Native target format changed since preflight.");
      if(!matches(result)){for(const [k,v] of Object.entries(format)){if(k.startsWith("fontName")?String(result[k]).toLowerCase()===v.toLowerCase():result[k]===expected(k))continue;attempted=true;font[fields[k]]=k==="bold"||k==="italic"?(v?-1:0):expected(k);}}
      if(!matches(state(exact(p.a,p.b,p.text)).result))throw Error("Requested native font field readback differs.");verified++;
    }}catch(e){failed={code:e.code||"TEXT_FORMAT_WRITE_UNVERIFIED",message:e.message,possiblyApplied:attempted,replay:false};}
  try{
    let complements=0,final=0;for(const p of pieces){const value=state(exact(p.a,p.b,p.text)).result;if(p.target?matches(value):eq(p.baseline,value)){if(p.target)final++;else complements++;}}
    const after=wpsConnectorWppStrictDocumentSnapshot(),bodyPreserved=guard()&&before.raw===after.raw&&before.count===after.count&&JSON.stringify(before.bounds)===JSON.stringify(after.bounds),outside=pieces.length-plan.length,ok=!failed&&bodyPreserved&&complements===outside&&final===plan.length;
    return {host:"wpp",status:ok?"completed":"stopped",blocksOk:ok,verification:{ok,status:ok?"passed":"mismatch",verifiedTargets:final,requestedTargets:plan.length,verifiedSameParagraphComplementRanges:complements,sameParagraphComplementRanges:outside,requestedFieldsVerified:Object.keys(format),originalTextAndTableBoundsPreserved:bodyPreserved,otherParagraphFormattingNotCovered:true,unrequestedFontFieldsNotCovered:true},timings:{totalMs:Date.now()-began},...(!ok?{failure:failed||{code:"TEXT_FORMAT_WRITE_UNVERIFIED",possiblyApplied:attempted,replay:false}}:{})};
  }catch(e){return {host:"wpp",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown",verifiedTargets:verified},failure:{code:e.code||"TEXT_FORMAT_WRITE_UNVERIFIED",message:e.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
}
function wpsConnectorWppFormatDigitFontVerified(input={}){
  const began=Date.now(),fontName=input.fontName??"Times New Roman";
  if(fontName!=="Times New Roman"||input.scope!=="bodyIncludingTables"||typeof input.expectedDocumentText!=="string"||!input.expectedDocumentText.length||input.expectedDocumentText.length>12000||input.operationScope?.mode==="selection")wpsConnectorFail("PLAN_DIGIT_FONT_ARGUMENT","Explicit bodyIncludingTables, complete exact expectedDocumentText <=12000 and Times New Roman required; no arbitrary text/range.");
  const rev=wpsConnectorWppRevisionState();if(rev.trackChangesState||rev.revisionCount!==0)wpsConnectorFail("PLAN_DIGIT_FONT_UNVERIFIABLE","No tracked changes/revisions allowed.");
  const before=wpsConnectorWppStrictDocumentSnapshot(),doc=before.model.document;
  if(before.model.text!==input.expectedDocumentText||typeof doc.Range!=="function")wpsConnectorFail("PLAN_DIGIT_FONT_TARGET_CHANGED","Complete normalized document text does not match; no write.",{possiblyApplied:false});
  const exactRange=(start,end,text)=>{
    const range=doc.Range(start,end);
    if(!range||Number(wpsConnectorMember(range,"Start"))!==start||Number(wpsConnectorMember(range,"End"))!==end||wpsConnectorMember(range,"Text")!==text)wpsConnectorFail("PLAN_DIGIT_FONT_RANGE_UNVERIFIABLE","Native digit/non-digit range coordinates/text cannot be proven.",{start,end,possiblyApplied:false});
    return range;
  };
  const fontState=(range,text,digits)=>{
    const font=wpsConnectorMember(range,"Font");if(!font)wpsConnectorFail("PLAN_DIGIT_FONT_UNVERIFIABLE","Native font object unavailable.");
    const state={};
    for(const key of ["NameAscii","NameFarEast","NameOther","NameBi","Name","Size","Bold","Italic","Underline","Color"]){
      const value=wpsConnectorSafeGet(font,key);if((typeof value==="string"&&value.length>0)||(typeof value==="number"&&Number.isFinite(value))||typeof value==="boolean")state[key]=value;
    }
    const ascii=typeof state.NameAscii==="string"&&state.NameAscii.trim(),farEast=typeof state.NameFarEast==="string"&&state.NameFarEast.trim();
    if((digits||/[\x20-\x7e]/.test(text))&&!ascii||/[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef]/.test(text)&&!farEast||!digits&&!ascii&&!farEast)wpsConnectorFail("PLAN_DIGIT_FONT_UNVERIFIABLE","Required native ASCII/Far East font is mixed or unavailable; no silent font inference.",{digits});
    return {font,state};
  };
  const runs=[];let coverage="",lastEnd=-1;
  for(let i=1;i<=before.count;i++){
    const range=doc.Paragraphs.Item(i)?.Range,raw=wpsConnectorMember(range,"Text"),start=Number(wpsConnectorMember(range,"Start")),end=Number(wpsConnectorMember(range,"End"));
    if(typeof raw!=="string"||!Number.isInteger(start)||!Number.isInteger(end)||end<start||start<lastEnd)wpsConnectorFail("PLAN_DIGIT_FONT_UNVERIFIABLE","Native paragraph inventory bounds unavailable or overlap.",{paragraphIndex:i});
    lastEnd=end;
    const text=raw.replace(/[\r\n\x07]+$/,"");
    if(/[\r\n\x07]/.test(text))wpsConnectorFail("PLAN_DIGIT_FONT_UNVERIFIABLE","Paragraph text contains unsupported interior structural markers.",{paragraphIndex:i});
    coverage+=text;
    for(const match of text.matchAll(/[0-9]+|[^0-9]+/g)){
      const segment=match[0],offset=match.index,a=start+offset,b=a+segment.length,digits=/^[0-9]+$/.test(segment);
      if(b>end)wpsConnectorFail("PLAN_DIGIT_FONT_RANGE_UNVERIFIABLE","Native paragraph text offsets exceed its range.",{paragraphIndex:i});
      const run=exactRange(a,b,segment),native=fontState(run,segment,digits);
      runs.push({start:a,end:b,text:segment,digits,baseline:native.state});if(runs.length>600)wpsConnectorFail("PLAN_DIGIT_FONT_UNVERIFIABLE","Body exceeds 600 exact native runs; split or use smaller document.");
    }
  }
  if(coverage!==before.model.text.replace(/[\r\n\x07]/g,""))wpsConnectorFail("PLAN_DIGIT_FONT_UNVERIFIABLE","Native paragraph enumeration does not cover every visible character; no write.",{coverageLength:coverage.length,expectedLength:before.model.text.replace(/[\r\n\x07]/g,"").length});
  const digitRuns=runs.filter(r=>r.digits),nonDigitRuns=runs.filter(r=>!r.digits);
  const equal=(expected,actual)=>JSON.stringify(expected)===JSON.stringify(actual);
  const digitOther=s=>Object.fromEntries(Object.entries(s).filter(([k])=>k!=="NameAscii"&&k!=="Name"));
  const matchFont=s=>typeof s.NameAscii==="string"&&s.NameAscii.toLowerCase()===fontName.toLowerCase();
  let attempted=false,verifiedRuns=0,verifiedDigits=0,failed=null;
  try{
    for(const r of digitRuns){
      const range=exactRange(r.start,r.end,r.text),{font,state}=fontState(range,r.text,true);
      if(!equal(state,r.baseline))throw Error("Native digit range font changed since preflight.");
      if(!matchFont(state)){attempted=true;font.NameAscii=fontName;}
      const current=fontState(exactRange(r.start,r.end,r.text),r.text,true).state;
      if(!matchFont(current)||!equal(digitOther(current),digitOther(r.baseline)))throw Error("Native digit font readback differs or other font attributes changed.");
      verifiedRuns++;verifiedDigits+=r.text.length;
    }
  }catch(error){failed={code:error.code||"DIGIT_FONT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false};}
  try{
    let nonDigitVerified=0;
    for(const r of nonDigitRuns){const state=fontState(exactRange(r.start,r.end,r.text),r.text,false).state;if(equal(r.baseline,state))nonDigitVerified++;}
    const after=wpsConnectorWppStrictDocumentSnapshot(),bodyPreserved=before.raw===after.raw&&before.count===after.count&&JSON.stringify(before.bounds)===JSON.stringify(after.bounds);
    // Final whole targeted set catches a later adjacent-range spill.
    let finalDigitRuns=0;for(const r of digitRuns){const state=fontState(exactRange(r.start,r.end,r.text),r.text,true).state;if(matchFont(state)&&equal(digitOther(state),digitOther(r.baseline)))finalDigitRuns++;}
    const ok=!failed&&bodyPreserved&&nonDigitVerified===nonDigitRuns.length&&finalDigitRuns===digitRuns.length;
    return {host:"wpp",scope:"bodyIncludingTables",status:ok?"completed":"stopped",blocksOk:ok,fontName,verification:{ok,status:ok?"passed":"mismatch",digitRuns:digitRuns.length,verifiedDigitRuns:finalDigitRuns,verifiedDigits,nonDigitRuns:nonDigitRuns.length,verifiedNonDigitRuns:nonDigitVerified,originalTextAndTablesPreserved:bodyPreserved,fontFieldsVerified:["NameAscii","NameFarEast","otherReadableNativeFontFields"],headersFootersNotCovered:true},timings:{totalMs:Date.now()-began},...(!ok?{failure:failed||{code:"DIGIT_FONT_UNVERIFIED",possiblyApplied:attempted,replay:false}}:{})};
  }catch(error){return {host:"wpp",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown",verifiedDigitRuns:verifiedRuns},failure:{code:error.code||"DIGIT_FONT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
}
function wpsConnectorWppFormatParagraphsVerified(input={}){
  if(input.operationScope?.mode==="selection")wpsConnectorFail("PLAN_SCOPE_MISMATCH","Exact body formatting requires document scope.");
  const began=Date.now(),core=globalThis.ConnectorIncremental,plan=core.verifiedParagraphFormatPlan(input,"wpp");
  const rev=wpsConnectorWppRevisionState();if(rev.trackChangesState||rev.revisionCount!==0)wpsConnectorFail("PLAN_DOCUMENT_FORMAT_UNVERIFIABLE","Verified formatting requires no tracked changes/revisions.");
  const before=wpsConnectorWppStrictDocumentSnapshot(),prepared=[];
  // Entire plan preflight, including native format property capability, before setters.
  for(const target of plan.targets){
    const range=wpsConnectorWppStrictParagraphTarget(before,target);
    let expected={...plan.format},indentVerification=null;
    if(expected.firstLineIndentChars!==undefined){
      const pf=wpsConnectorMember(range,"ParagraphFormat"),native=wpsConnectorSafeGet(pf,"CharacterUnitFirstLineIndent");
      if(typeof native==="number"&&Number.isFinite(native)&&Math.abs(native)<1000)indentVerification={unit:"nativeCharacters",requestedChars:expected.firstLineIndentChars};
      else{
        const size=expected.fontSize??wpsConnectorMember(wpsConnectorMember(range,"Font"),"Size");
        if(typeof size!=="number"||!Number.isFinite(size)||size<6||size>72)wpsConnectorFail("PLAN_PARAGRAPH_FORMAT_UNVERIFIABLE","Character indent unavailable and actual font size cannot establish equivalent points.");
        indentVerification={unit:"equivalentPoints",requestedChars:expected.firstLineIndentChars,fontSize:size,requestedPoints:expected.firstLineIndentChars*size};
        expected.firstLineIndent=indentVerification.requestedPoints;delete expected.firstLineIndentChars;
      }
    }
    const baseline=wpsConnectorWppStrictParagraphFields(range,expected);prepared.push({target,range,baseline,expected,indentVerification});
  }

  const results=[];let attempted=false;
  try{
    for(const {target,range,expected,indentVerification} of prepared){
      const pf={},font={};for(const [k,v] of Object.entries(expected))(["fontSize","bold","italic"].includes(k)?font:pf)[k]=v;
      attempted=true;
      const a=wpsConnectorWppApplyParagraphFormatToRange(range,pf),b=wpsConnectorWppApplyFontFormatToRange(range,font);
      if(a.rejected.length||b.rejected.length)wpsConnectorFail("PARAGRAPH_FORMAT_WRITE_FAILED","Native formatting setter rejected a field.",{index:target.index,rejected:[...a.rejected,...b.rejected]});
      const actual=wpsConnectorWppStrictParagraphFields(range,expected),ok=core.verifiedParagraphFormatsMatch(expected,actual);
      results.push({index:target.index,ok,actual,...(indentVerification?{indentVerification}:{})});
      if(!ok)break;
    }
    const after=wpsConnectorWppStrictDocumentSnapshot(),unchanged=before.raw===after.raw&&before.count===after.count,tableUnchanged=JSON.stringify(before.bounds)===JSON.stringify(after.bounds);
    const ok=results.length===plan.targets.length&&results.every(x=>x.ok)&&unchanged&&tableUnchanged;
    return {host:"wpp",status:ok?"completed":"stopped",blocksOk:ok,results,verification:{ok,status:ok?"passed":"mismatch",expectedTargets:plan.targets.length,verifiedTargets:results.filter(x=>x.ok).length,originalTextPreserved:unchanged,tableStructurePreserved:tableUnchanged},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"PARAGRAPH_FORMAT_UNVERIFIED",possiblyApplied:attempted,replay:false}}:{})};
  }catch(error){return {host:"wpp",status:"stopped",blocksOk:false,results,verification:{ok:false,status:"unknown"},failure:{code:error.code||"PARAGRAPH_FORMAT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
}
function wpsConnectorWppApplyParagraphFormatByIndexes(input = {}) {
  const started = Date.now();
  const resolved = wpsConnectorWppParagraphIndexesFromInput(input);
  if (!resolved.indexes.length) wpsConnectorFail("INVALID_ARGUMENT", "paragraphIndexes or startParagraphIndex/endParagraphIndex is required.", { fields: ["paragraphIndexes", "startParagraphIndex", "endParagraphIndex"] });
  const options = wpsConnectorWppResultOptions(input);
  const needsDetails = !options.summaryOnly || options.includeText || options.includeRanges;
  const format = wpsConnectorWppParagraphFormatInput(input);
  const fontFormat = { ...(input.font || {}) };
  const dryRun = Boolean(input.dryRun);
  const results = [];
  const fastPath = input.fastPath !== false && !dryRun;
  const grouped = fastPath ? wpsConnectorWppParagraphGroups(resolved.indexes) : [];
  const groupResults = new Map();
  if (input.expectedTexts && typeof input.expectedTexts === "object") {
    for (const paragraphIndex of resolved.indexes) {
      const expected = input.expectedTexts[paragraphIndex] ?? input.expectedTexts[String(paragraphIndex)];
      if (expected !== undefined) wpsConnectorWppAssertExpectedParagraphText(paragraphIndex, expected);
    }
  }
  for (const group of grouped) {
    const range = wpsConnectorWppCombinedParagraphRange(group);
    const applied = wpsConnectorWppApplyParagraphFormatToRange(range, format);
    const fontApplied = wpsConnectorWppApplyFontFormatToRange(range, fontFormat);
    for (const paragraphIndex of group) groupResults.set(paragraphIndex, { accepted: [...applied.accepted, ...fontApplied.accepted], rejected: [...applied.rejected, ...fontApplied.rejected] });
  }
  for (const paragraphIndex of resolved.indexes) {
    const range = wpsConnectorWppParagraphRange(paragraphIndex).range;
    const item = needsDetails ? wpsConnectorWppParagraphItem(paragraphIndex) : null;
    const before = needsDetails ? wpsConnectorWppParagraphFormatSummary(range) : null;
    const beforeFont = needsDetails ? wpsConnectorWppFontFormatSummary(range) : null;
    const fastResult = groupResults.get(paragraphIndex);
    const applied = fastResult ? { accepted: fastResult.accepted.filter((field) => !field.startsWith("font.")), rejected: fastResult.rejected.filter((field) => !field.startsWith("font.")) } : (dryRun ? { accepted: [], rejected: [] } : wpsConnectorWppApplyParagraphFormatToRange(range, format));
    const fontApplied = fastResult ? { accepted: fastResult.accepted.filter((field) => field.startsWith("font.")), rejected: fastResult.rejected.filter((field) => field.startsWith("font.")) } : (dryRun ? { accepted: [], rejected: [] } : wpsConnectorWppApplyFontFormatToRange(range, fontFormat));
    const after = needsDetails ? (dryRun ? before : wpsConnectorWppParagraphFormatSummary(range)) : null;
    const afterFont = needsDetails ? (dryRun ? beforeFont : wpsConnectorWppFontFormatSummary(range)) : null;
    results.push({ paragraphIndex, ok: dryRun || applied.accepted.length > 0 || fontApplied.accepted.length > 0 || (Object.keys(format).length === 0 && Object.keys(fontFormat).length === 0), dryRun, affectedRange: item?.range, textPreview: item?.preview, styleName: item?.styleName, beforeFormat: before, beforeFont, effectiveFormat: after, font: afterFont, hostAcceptedFields: [...applied.accepted, ...fontApplied.accepted], hostRejectedFields: [...applied.rejected, ...fontApplied.rejected] });
  }
  const readback = needsDetails ? results.map((result) => ({ paragraphIndex: result.paragraphIndex, affectedRange: result.affectedRange, textPreview: result.textPreview, styleName: result.styleName, format: result.effectiveFormat, font: result.font })) : [];
  const merged = needsDetails ? wpsConnectorWppMergeParagraphFormats(readback) : { effectiveFormat: {}, mixedFields: [] };
  const full = { host: "wpp", applied: !dryRun && results.some((result) => result.hostAcceptedFields.length > 0), dryRun, fastPath: fastPath ? "contiguous-range" : "per-paragraph", hostCallsSaved: fastPath ? Math.max(0, resolved.indexes.length - grouped.length) : 0, paragraphCount: resolved.paragraphCount, affectedCount: results.length, affectedParagraphIndexes: resolved.indexes, affectedParagraphs: results, effectiveFormat: merged.effectiveFormat, mixedFields: merged.mixedFields, perParagraphFormats: readback, hostAcceptedFields: [...new Set(results.flatMap((result) => result.hostAcceptedFields))], hostRejectedFields: [...new Set(results.flatMap((result) => result.hostRejectedFields))], elapsedMs: Date.now() - started };
  return wpsConnectorWppSlimParagraphResult(full, input);
}
function wpsConnectorWppCopyParagraphFormat(input = {}) {
  const started = Date.now();
  const sourceIndex = wpsConnectorInteger(input.sourceParagraphIndex, "sourceParagraphIndex", 1);
  const sourceRange = wpsConnectorWppParagraphRange(sourceIndex).range;
  const sourceFormat = wpsConnectorWppParagraphFormatSummary(sourceRange);
  const sourceFont = wpsConnectorWppFontFormatSummary(sourceRange);
  const fields = Array.isArray(input.fields) && input.fields.length ? input.fields : ["alignment", "lineSpacingRule", "lineSpacingValue", "spaceBefore", "spaceAfter", "firstLineIndent", "leftIndent", "rightIndent", "keepWithNext", "pageBreakBefore"];
  const format = {};
  for (const field of fields) if (sourceFormat[field] !== undefined && sourceFormat[field] !== null) format[field] = sourceFormat[field];
  const font = input.includeFont ? sourceFont : {};
  const targetInput = { paragraphIndexes: input.targetParagraphIndexes, startParagraphIndex: input.startParagraphIndex, endParagraphIndex: input.endParagraphIndex };
  const target = wpsConnectorWppParagraphIndexesFromInput(targetInput);
  if (!target.indexes.length) wpsConnectorFail("INVALID_ARGUMENT", "targetParagraphIndexes or target range is required.", { fields: ["targetParagraphIndexes", "startParagraphIndex", "endParagraphIndex"] });
  const result = wpsConnectorWppApplyParagraphFormatByIndexes({ ...input, paragraphIndexes: target.indexes, format, font, dryRun: Boolean(input.dryRun), preview: input.preview });
  const full = { ...result, copied: !result.dryRun && result.applied, sourceParagraphIndex: sourceIndex, sourceFormat, sourceFont, includeFont: Boolean(input.includeFont), copiedFields: [...Object.keys(format), ...Object.keys(font).map((field) => `font.${field}`)], targetParagraphIndexes: target.indexes, elapsedMs: Date.now() - started };
  return wpsConnectorWppSlimParagraphResult(full, input);
}
function wpsConnectorWppCopySelectedParagraphFormatToIndexes(input = {}) {
  const selected = wpsConnectorWppSelectedParagraphRangeInfo();
  const sourceFormat = wpsConnectorWppParagraphFormatSummary(selected.range);
  const sourceFont = wpsConnectorWppFontFormatSummary(selected.range);
  const fields = Array.isArray(input.fields) && input.fields.length ? input.fields : ["alignment", "lineSpacingRule", "lineSpacingValue", "spaceBefore", "spaceAfter", "firstLineIndent", "leftIndent", "rightIndent", "keepWithNext", "pageBreakBefore"];
  const format = {};
  for (const field of fields) if (sourceFormat[field] !== undefined && sourceFormat[field] !== null) format[field] = sourceFormat[field];
  const font = input.includeFont ? sourceFont : {};
  const target = wpsConnectorWppParagraphIndexesFromInput({ paragraphIndexes: input.targetParagraphIndexes, startParagraphIndex: input.startParagraphIndex, endParagraphIndex: input.endParagraphIndex });
  if (!target.indexes.length) wpsConnectorFail("INVALID_ARGUMENT", "targetParagraphIndexes or target range is required.", { fields: ["targetParagraphIndexes", "startParagraphIndex", "endParagraphIndex"] });
  const started = Date.now();
  const result = wpsConnectorWppApplyParagraphFormatByIndexes({ ...input, paragraphIndexes: target.indexes, format, font, dryRun: Boolean(input.dryRun), preview: input.preview });
  const full = { ...result, copied: !result.dryRun && result.applied, sourceParagraphIndex: selected.paragraphIndex, sourceRange: selected.details, sourceFormat, sourceFont, includeFont: Boolean(input.includeFont), copiedFields: [...Object.keys(format), ...Object.keys(font).map((field) => `font.${field}`)], targetParagraphIndexes: target.indexes, elapsedMs: Date.now() - started };
  return wpsConnectorWppSlimParagraphResult(full, input);
}
function wpsConnectorWppCompareParagraphFormat(input = {}) {
  const started = Date.now();
  const options = wpsConnectorWppResultOptions(input);
  const needsDetails = !options.summaryOnly || options.includeText || options.includeRanges;
  const sourceIndex = wpsConnectorInteger(input.sourceParagraphIndex, "sourceParagraphIndex", 1);
  const sourceRange = wpsConnectorWppParagraphRange(sourceIndex).range;
  const sourceFormat = wpsConnectorWppParagraphFormatSummary(sourceRange);
  const sourceFont = wpsConnectorWppFontFormatSummary(sourceRange);
  const fields = Array.isArray(input.fields) && input.fields.length ? input.fields : ["alignment", "lineSpacingRule", "lineSpacingValue", "spaceBefore", "spaceAfter", "firstLineIndent", "leftIndent", "rightIndent", "keepWithNext", "pageBreakBefore"];
  const target = wpsConnectorWppParagraphIndexesFromInput({ paragraphIndexes: input.targetParagraphIndexes, startParagraphIndex: input.startParagraphIndex, endParagraphIndex: input.endParagraphIndex });
  if (!target.indexes.length) wpsConnectorFail("INVALID_ARGUMENT", "targetParagraphIndexes or target range is required.", { fields: ["targetParagraphIndexes", "startParagraphIndex", "endParagraphIndex"] });
  const comparisons = target.indexes.map((paragraphIndex) => {
    const range = wpsConnectorWppParagraphRange(paragraphIndex).range;
    const targetFormat = wpsConnectorWppParagraphFormatSummary(range);
    const targetFont = wpsConnectorWppFontFormatSummary(range);
    const diffs = [];
    for (const field of fields) if (String(sourceFormat[field]) !== String(targetFormat[field])) diffs.push({ field, source: sourceFormat[field], target: targetFormat[field] });
    if (input.includeFont) for (const field of ["fontName", "fontNameFarEast", "fontNameAscii", "fontSize", "bold", "italic", "underline", "color"]) if (String(sourceFont[field]) !== String(targetFont[field])) diffs.push({ field: `font.${field}`, source: sourceFont[field], target: targetFont[field] });
    const item = needsDetails ? wpsConnectorWppParagraphItem(paragraphIndex) : null;
    return { paragraphIndex, matches: diffs.length === 0, differingFields: diffs.map((diff) => diff.field), diffs, textPreview: item?.preview, affectedRange: item?.range, format: needsDetails ? targetFormat : undefined, font: needsDetails ? targetFont : undefined };
  });
  const full = { host: "wpp", sourceParagraphIndex: sourceIndex, sourceFormat, sourceFont: input.includeFont ? sourceFont : undefined, includeFont: Boolean(input.includeFont), targetParagraphIndexes: target.indexes, allMatch: comparisons.every((item) => item.matches), diffCount: comparisons.reduce((sum, item) => sum + item.differingFields.length, 0), comparisons, elapsedMs: Date.now() - started };
  return wpsConnectorWppSlimParagraphResult(full, input);
}
function wpsConnectorWppListStyles() {
  const styles = wpsConnectorApp().ActiveDocument?.Styles;
  const count = Number(wpsConnectorSafeGet(styles, "Count") || 0);
  const items = [];
  for (let i = 1; i <= count; i += 1) {
    try { const style = styles.Item(i); items.push({ index: i, name: String(wpsConnectorSafeGet(style, "NameLocal") || wpsConnectorSafeGet(style, "Name") || ""), type: wpsConnectorSafeGet(style, "Type") }); } catch {}
  }
  const builtIn = ["标题1", "标题2", "标题3", "正文", "项目符号", "编号列表", "Heading 1", "Heading 2", "Heading 3", "Normal"];
  return { host: "wpp", count: items.length, styles: items.filter((item) => item.name), builtIn };
}
function wpsConnectorWppApplyStyleVerified(input={}) {
  const started=Date.now(),plan=globalThis.ConnectorIncremental.verifiedApplyStylePlan(input,"wpp");
  const fail=(message,details={})=>wpsConnectorFail("PLAN_STYLE_UNVERIFIABLE",message,{...details,possiblyApplied:false});
  const snapshot=()=>{
    const state=wpsConnectorWppStrictDocumentSnapshot(),doc=state.model.document,track=wpsConnectorMember(doc,"TrackRevisions"),revisions=wpsConnectorMember(doc.Revisions,"Count");
    if(![false,0].includes(track)||revisions!==0||state.count>500)fail("Complete native revision-free body with at most 500 paragraphs required.");
    const styles=doc.Styles,count=wpsConnectorMember(styles,"Count");
    if(!Number.isInteger(count)||count<1||count>1000||typeof styles.Item!=="function")fail("Native document style inventory unavailable.");
    let chosen;try{chosen=styles.Item(plan.styleName);}catch{fail("Named style absent from native style inventory.");}
    if(!chosen||wpsConnectorMember(chosen,"NameLocal")!==plan.styleName||wpsConnectorMember(chosen,"Type")!==1)fail("Only exact existing localized paragraph style (native Type=1) supported.");
    const identities=[];for(let index=1;index<=state.count;index++){
      const range=doc.Paragraphs.Item(index)?.Range,style=wpsConnectorMember(range,"Style"),name=typeof style==="string"?style:wpsConnectorMember(style,"NameLocal");
      if(typeof name!=="string"||!name.length||name==="[object Object]")fail("Native paragraph style identity unreadable.",{index});identities.push(name);
    }
    return {...state,styleCount:count,identities};
  };
  const before=snapshot(),target=wpsConnectorWppStrictParagraphTarget(before,plan);
  let attempted=false;
  try{
    if(before.identities[plan.offset]!==plan.styleName){attempted=true;target.Style=plan.styleName;}
    const after=snapshot(),targetStyle=after.identities[plan.offset],otherStyles=before.identities.every((v,i)=>i===plan.offset||v===after.identities[i]);
    const unchanged=before.raw===after.raw&&before.count===after.count&&JSON.stringify(before.bounds)===JSON.stringify(after.bounds),ok=targetStyle===plan.styleName&&otherStyles&&unchanged&&before.styleCount===after.styleCount;
    return {host:"wpp",status:ok?"completed":"stopped",blocksOk:ok,index:plan.index,styleName:targetStyle,verification:{ok,status:ok?"passed":"mismatch",styleIdentityVerified:targetStyle===plan.styleName,otherParagraphStylesPreserved:otherStyles,originalTextAndTableBoundsPreserved:unchanged,styleInventoryCountPreserved:before.styleCount===after.styleCount,globalStyleDefinitionSetterCalled:false},timings:{totalMs:Date.now()-started},...(!ok?{failure:{code:"STYLE_VERIFY_MISMATCH",possiblyApplied:attempted,replay:false,message:"Native style or control snapshot differs; inspect before further action."}}:{})};
  }catch(e){return {host:"wpp",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"STYLE_VERIFY_UNAVAILABLE",possiblyApplied:attempted,replay:false,message:e.message},timings:{totalMs:Date.now()-started}};}
}
function wpsConnectorWppApplyStyle(input = {}) {
  const styleName = String(input.styleName || "").trim();
  if (!styleName) wpsConnectorFail("INVALID_ARGUMENT", "styleName is required.", { field: "styleName" });
  const range = wpsConnectorWppOptionalRange(input);
  const lower = styleName.toLowerCase();
  const accepted = [];
  const rejected = [];
  try {
    if (["项目符号", "bullet", "bullets"].includes(lower)) { range.ListFormat?.ApplyBulletDefault?.(); accepted.push("list.bullet"); }
    else if (["编号列表", "number", "numbered", "numbering"].includes(lower)) { range.ListFormat?.ApplyNumberDefault?.(); accepted.push("list.number"); }
    else { range.Style = styleName; accepted.push("styleName"); }
  } catch (error) { rejected.push("styleName"); }
  const affectedRange = wpsConnectorWppRangeDetails(range);
  return { host: "wpp", applied: accepted.length > 0, styleName, affectedRange, effectiveFormat: { styleName: wpsConnectorWppRangeStyleName(range) || styleName }, hostAcceptedFields: accepted, hostRejectedFields: rejected };
}
function wpsConnectorWppInsertionRange(input = {}) {
  if (input.start !== undefined) return wpsConnectorWppResolveRange({ start: input.start, end: input.start }).range;
  return wpsConnectorWppSelectionRange();
}
function wpsConnectorWppInsertPageBreak(input = {}) {
  const range = wpsConnectorWppInsertionRange(input);
  try { if (typeof range.InsertBreak === "function") range.InsertBreak(7); else wpsConnectorApp().Selection?.InsertBreak?.(7); } catch (error) { wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer failed to insert page break.", { hostMessage: error.message }); }
  return { host: "wpp", inserted: true, breakType: "page", affectedRange: wpsConnectorWppRangeDetails(range) };
}
function wpsConnectorWppInsertParagraphBreak(input = {}) {
  const range = wpsConnectorWppInsertionRange(input);
  try { if (typeof range.InsertParagraphBefore === "function") range.InsertParagraphBefore(); else if (typeof range.InsertAfter === "function") range.InsertAfter("\r"); else wpsConnectorApp().Selection?.TypeParagraph?.(); } catch (error) { wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer failed to insert paragraph break.", { hostMessage: error.message }); }
  return { host: "wpp", inserted: true, breakType: "paragraph", affectedRange: wpsConnectorWppRangeDetails(range) };
}
function wpsConnectorWppDeleteExtraBlankParagraphs() {
  const paragraphs = wpsConnectorApp().ActiveDocument?.Paragraphs;
  const count = Number(wpsConnectorSafeGet(paragraphs, "Count") || 0);
  if (!paragraphs) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer paragraphs collection is not available.");
  let deletedCount = 0;
  let previousBlank = false;
  for (let i = count; i >= 1; i -= 1) {
    let range = null;
    try { range = paragraphs.Item(i).Range; } catch { continue; }
    const text = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(range?.Text)).replace(/\n/g, "").trim();
    const blank = text === "";
    if (blank && previousBlank) { try { range.Delete(); deletedCount += 1; } catch {} }
    previousBlank = blank;
  }
  return { host: "wpp", applied: deletedCount > 0, deletedCount, paragraphCountBefore: count };
}


function wpsConnectorWppRangeContext(range, cachedParagraphs = null, knownParagraphIndex = null, cachedTables = null) {
  const context = { paragraphIndex: knownParagraphIndex, isInsideTable: false, tableIndex: null, cellRow: null, cellColumn: null };
  if (knownParagraphIndex === null) try {
    const paragraphs = cachedParagraphs ? null : wpsConnectorApp().ActiveDocument?.Paragraphs;
    const count = cachedParagraphs ? cachedParagraphs.length : Number(wpsConnectorSafeGet(paragraphs, "Count") || 0);
    const start = Number(wpsConnectorSafeGet(range, "Start"));
    let matchStart = -Infinity;
    let finalParagraphEnd = null;
    for (let i = 1; i <= count; i += 1) {
      try {
        const pr = cachedParagraphs ? cachedParagraphs[i - 1] : paragraphs.Item(i).Range;
        if (!pr) continue;
        const ps = Number(cachedParagraphs ? pr.start : wpsConnectorSafeGet(pr, "Start"));
        const pe = Number(cachedParagraphs ? pr.end : wpsConnectorSafeGet(pr, "End"));
        if (!Number.isFinite(ps) || !Number.isFinite(pe) || pe < ps) continue;
        if (i === count) finalParagraphEnd = pe;
        // Paragraph ranges are half-open: at a shared boundary, the next
        // paragraph owns the caret. Prefer the greatest matching start if the
        // host reports overlapping ranges.
        if (Number.isFinite(start) && start >= ps && start < pe && ps >= matchStart) {
          context.paragraphIndex = i;
          matchStart = ps;
        }
      } catch {}
    }
    // Word/WPS can place a caret exactly at the document's final End, outside
    // every half-open paragraph range; attribute that position to the last one.
    if (!context.paragraphIndex && Number.isFinite(start) && count > 0 && start === finalParagraphEnd) context.paragraphIndex = count;
  } catch {}
  try { context.isInsideTable = Boolean(wpsConnectorMember(range, "Information", 12)); } catch {}
  try {
    const cells = range.Cells;
    const cell = Number(wpsConnectorSafeGet(cells, "Count") || 0) ? cells.Item(1) : null;
    if (cell) {
      context.isInsideTable = true;
      context.cellRow = wpsConnectorSafeGet(cell, "RowIndex");
      context.cellColumn = wpsConnectorSafeGet(cell, "ColumnIndex");
    }
  } catch {}
  try {
    const tables = cachedTables === null ? wpsConnectorApp().ActiveDocument?.Tables : null;
    const tableCount = cachedTables === null ? Number(wpsConnectorSafeGet(tables, "Count") || 0) : cachedTables.length;
    const start = Number(wpsConnectorSafeGet(range, "Start"));
    for (let i = 1; i <= tableCount; i += 1) {
      const tr = cachedTables === null ? tables.Item(i).Range : cachedTables[i - 1];
      if (!tr) continue;
      const ts = cachedTables === null ? Number(wpsConnectorSafeGet(tr, "Start")) : tr.start;
      const te = cachedTables === null ? Number(wpsConnectorSafeGet(tr, "End")) : tr.end;
      if (Number.isFinite(start) && start >= ts && start <= te) { context.tableIndex = i; break; }
    }
  } catch {}
  return context;
}
function wpsConnectorWppParagraphs() {
  const paragraphs = wpsConnectorApp().ActiveDocument?.Paragraphs;
  if (!paragraphs) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer paragraphs collection is not available.");
  return paragraphs;
}
function wpsConnectorWppParagraphRange(index) {
  const paragraphs = wpsConnectorWppParagraphs();
  const count = Number(wpsConnectorSafeGet(paragraphs, "Count") || 0);
  const paragraphIndex = wpsConnectorInteger(index, "index", 1);
  if (paragraphIndex > count) wpsConnectorFail("PARAGRAPH_NOT_FOUND", "Paragraph not found: " + paragraphIndex, { index: paragraphIndex, paragraphCount: count });
  return { paragraphIndex, paragraphCount: count, range: paragraphs.Item(paragraphIndex).Range };
}
function wpsConnectorWppParagraphGroups(indexes) {
  const sorted = [...new Set(indexes)].sort((a, b) => a - b);
  const groups = [];
  for (const index of sorted) {
    const last = groups[groups.length - 1];
    if (last && index === last[last.length - 1] + 1) last.push(index);
    else groups.push([index]);
  }
  return groups;
}
function wpsConnectorWppCombinedParagraphRange(indexes) {
  const first = wpsConnectorWppParagraphRange(indexes[0]).range;
  const last = wpsConnectorWppParagraphRange(indexes[indexes.length - 1]).range;
  const document = wpsConnectorApp().ActiveDocument;
  const start = Number(wpsConnectorSafeGet(first, "Start"));
  const end = Number(wpsConnectorSafeGet(last, "End"));
  if (document?.Range && Number.isFinite(start) && Number.isFinite(end)) return document.Range(start, end);
  return first;
}
function wpsConnectorWppParagraphItem(index, options = null) {
  const { paragraphIndex, paragraphCount, range } = options ? { paragraphIndex: index, paragraphCount: options.count, range: options.paragraphs.Item(index).Range } : wpsConnectorWppParagraphRange(index);
  // This range comes from the exact native Paragraphs.Item(index); never
  // rediscover its index by scanning the entire document (also on writes).
  const context = wpsConnectorWppRangeContext(range, null, paragraphIndex, options ? options.tableBounds() : null);
  const details = wpsConnectorWppRangeDetails(range, { ...(options ? { model: options.model() } : {}), context });
  const text = details.text.replace(new RegExp("\\n+$", "g"), "");
  return { index: paragraphIndex, paragraphIndex, paragraphCount, text, preview: text.slice(0, 240), range: details, styleName: wpsConnectorWppRangeStyleName(range), formatSummary: wpsConnectorWppParagraphFormatSummary(range), ...context };
}
function wpsConnectorWppParagraphLightItem(index, options = {}) {
  const { paragraphIndex, paragraphCount, range } = options.paragraphs?{paragraphIndex:index,paragraphCount:options.count,range:options.paragraphs.Item(index).Range}:wpsConnectorWppParagraphRange(index);
  const fields = Array.isArray(options.fields) && options.fields.length ? options.fields : null;
  const want = (name, fallback) => !fields || fields.includes(name) ? true : Boolean(fallback);
  const wantTexture = want("text", want("preview", want("range", options.needRange)));
  const rawText = wantTexture?wpsConnectorWppNormalizeRangeText(wpsConnectorCall(range?.Text)):"";
  const text = rawText.replace(new RegExp("\\n+$", "g"), "");
  const wantStyle = !fields || fields.includes("style") || fields.includes("styleName");
  const wantRange = !fields || fields.includes("range") || options.needRange === true;
  const wantPreview = !fields || fields.includes("preview");
  let rangeValue = null;
  if (wantRange) {
    const nativeStart = Number(wpsConnectorSafeGet(range, "Start"));
    const nativeEnd = Number(wpsConnectorSafeGet(range, "End"));
    rangeValue = { nativeStart, nativeEnd, text, length: text.length, rangeId: wantRange ? wpsConnectorWppRegisterRange(range, "paragraph", { nativeStart, nativeEnd, text: rawText }) : undefined };
    if (rangeValue.rangeId === undefined) delete rangeValue.rangeId;
  }
  return {
    index: paragraphIndex, paragraphIndex, paragraphCount, text,
    preview: wantPreview ? text.slice(0, 240) : "",
    range: rangeValue,
    styleName: wantStyle ? wpsConnectorWppRangeStyleName(range) : "",
  };
}
const WPS_CONNECTOR_WPP_FAST_PATH_CONTROL = /[\x01\x07\x0b\x0c\x13\x14\x15]/;
function wpsConnectorWppFastPathStructure(document) {
  const collections = [["tables", "Tables"], ["omaths", "OMaths"], ["fields", "Fields"], ["revisions", "Revisions"]];
  const counts = {};
  for (const [name, member] of collections) {
    const collection = wpsConnectorSafeGet(document, member);
    if (collection === null || collection === undefined) return { ok: false, reason: `unprovable-structure:${name}-unavailable` };
    const value = Number(wpsConnectorSafeGet(collection, "Count"));
    if (!Number.isFinite(value)) return { ok: false, reason: `unprovable-structure:${name}-count-unavailable` };
    counts[name] = value;
    if (value !== 0) return { ok: false, reason: `unsupported-structure:${name}:${value}` };
  }
  return { ok: true, counts };
}
function wpsConnectorWppFastPathSampleIndexes(count, startIndex, endIndex) {
  const picked = new Set();
  const add = (value) => { if (Number.isInteger(value) && value >= 1 && value <= count) picked.add(value); };
  add(1);
  add(count);
  add(startIndex);
  add(endIndex);
  const steps = Math.min(count, 6);
  for (let i = 0; i < steps; i += 1) add(1 + Math.floor(((count - 1) * i) / Math.max(1, steps - 1)));
  return [...picked].sort((a, b) => a - b);
}
function wpsConnectorWppFastPathProof({ document, paragraphs, count, raw, startIndex, endIndex }) {
  const structure = wpsConnectorWppFastPathStructure(document);
  if (!structure.ok) return { ok: false, reason: structure.reason };
  if (WPS_CONNECTOR_WPP_FAST_PATH_CONTROL.test(raw)) return { ok: false, reason: "unsupported-structure:control-characters" };
  const parts = raw.replace(/\r\n/g, "\r").split("\r");
  if (parts.length && parts[parts.length - 1] === "") parts.pop();
  if (parts.length !== count) return { ok: false, reason: `split-count-mismatch:${parts.length}!=${count}` };
  const texts = parts.map((part) => wpsConnectorWppNormalizeRangeText(part));
  const sampledIndexes = wpsConnectorWppFastPathSampleIndexes(count, startIndex, endIndex);
  for (const index of sampledIndexes) {
    let nativeText = null;
    try { nativeText = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(paragraphs.Item(index)?.Range?.Text) || ""); }
    catch (error) { return { ok: false, reason: `boundary-read-failed:${index}:${error.message || String(error)}` }; }
    const expected = texts[index - 1].replace(new RegExp("\\n+$", "g"), "");
    const actual = nativeText.replace(new RegExp("\\n+$", "g"), "");
    if (expected !== actual) return { ok: false, reason: `boundary-mismatch:${index}`, detail: { index, expected, actual } };
  }
  return { ok: true, texts, sampledIndexes, structure: structure.counts };
}
function wpsConnectorWppAssertExpectedParagraphText(index, expectedText) {
  if (expectedText === undefined || expectedText === null) return null;
  const item = wpsConnectorWppParagraphItem(index);
  const expected = wpsConnectorWppNormalizeRangeText(String(expectedText)).replace(new RegExp("\\n+$", "g"), "");
  if (item.text !== expected) wpsConnectorFail("PARAGRAPH_TEXT_MISMATCH", "Paragraph text no longer matches the expected original text; refusing to write by index.", { index: item.paragraphIndex, expectedText: expected, actualText: item.text });
  return item;
}

function wpsConnectorWppListParagraphs(input = {}) {
  const started = Date.now();
  const paragraphs = wpsConnectorWppParagraphs();
  const count = Number(wpsConnectorSafeGet(paragraphs, "Count") || 0);
  const rangeMode = input.rangeMode || "paragraph";
  const start = input.start === undefined ? null : wpsConnectorInteger(input.start, "start", rangeMode === "text" ? 0 : 1);
  const end = input.end === undefined ? null : wpsConnectorInteger(input.end, "end", rangeMode === "text" ? 0 : 1);
  const startIndex = wpsConnectorInteger(input.startIndex ?? (rangeMode === "paragraph" ? start ?? 1 : 1), "startIndex", 1);
  const endIndex = input.endIndex !== undefined ? wpsConnectorInteger(input.endIndex, "endIndex", 1) : (rangeMode === "paragraph" && end !== null ? end : count);
  if (endIndex < startIndex) wpsConnectorFail("INVALID_ARGUMENT", "end index must be >= start index.", { startIndex, endIndex });
  const maxCount = input.maxCount === undefined ? 50 : wpsConnectorInteger(input.maxCount, "maxCount", 1);
  const maxMs = input.maxMs === undefined ? 2500 : wpsConnectorInteger(input.maxMs, "maxMs", 100);
  const lightweight = input.lightweight === true || Array.isArray(input.fields);
  const includeFormatSummary = input.includeFormatSummary !== false;
  const fields = Array.isArray(input.fields) && input.fields.length ? input.fields : null;
  const fieldsNeedRange = Boolean(fields && (fields.includes("range") || rangeMode === "text" || fields.includes("normalizedStart") || fields.includes("normalizedEnd") || fields.includes("nativeStart") || fields.includes("nativeEnd")));
  const fastFieldNames = new Set(["index", "paragraphIndex", "paragraphCount", "text", "preview", "indexSource"]);
  const canFastPath = lightweight && fields && rangeMode !== "text" && !fieldsNeedRange && fields.every((field) => fastFieldNames.has(field));
  let fastPartTexts = null;
  let fastPathReason = null;
  let fastPathProof = null;
  if (canFastPath) {
    try {
      const document = wpsConnectorApp().ActiveDocument;
      const content = document?.Content || document?.Range?.();
      const raw = String(wpsConnectorCall(content?.Text) || "");
      const proof = wpsConnectorWppFastPathProof({ document, paragraphs, count, raw, startIndex, endIndex });
      if (proof.ok) {
        fastPartTexts = proof.texts;
        fastPathProof = { structure: proof.structure, sampledIndexes: proof.sampledIndexes, samplingIsDetectionOnly: true };
      } else {
        fastPathReason = proof.reason;
      }
    } catch (error) { fastPartTexts = null; fastPathReason = `text-read-failed:${error.message || String(error)}`; }
  }
  const items = [];
  // Snapshot expensive document-wide data once per listing; never persist host
  // ranges across calls, as the document can change between pages.
  let cachedModel = null;
  let cachedTables;
  const fullOptions = {
    paragraphs, count,
    model: () => cachedModel || (cachedModel = wpsConnectorWppTextModel()),
    // Native Paragraphs.Item(i) supplies its own index; only table bounds need
    // lookup. Read once per listing and never cache across document changes.
    tableBounds: () => {
      if (cachedTables !== undefined) return cachedTables;
      try {
        const tables = wpsConnectorApp().ActiveDocument?.Tables;
        const count = Number(wpsConnectorSafeGet(tables, "Count"));
        if (!tables || !Number.isInteger(count) || count < 0) return (cachedTables = null);
        cachedTables = Array.from({ length: count }, (_, n) => {
          const range = tables.Item(n + 1).Range;
          return { start: Number(wpsConnectorSafeGet(range, "Start")), end: Number(wpsConnectorSafeGet(range, "End")) };
        });
      } catch { cachedTables = null; }
      return cachedTables;
    },
  };
  let lastIndex = startIndex - 1;
  let stoppedByTimeout = false, unreadableCount=0;
  for (let i = startIndex; i <= count && i <= endIndex && items.length < maxCount; i += 1) {
    // Proven snapshot assembly needs no native round trips. Native fallback still
    // returns at least one attempted row after setup; maxMs is a soft host-call budget.
    if (!fastPartTexts && i>startIndex && Date.now()-started>maxMs) { stoppedByTimeout=true;break; }
    let full = null;
    try {
      if (fastPartTexts) {
        const fastText = fastPartTexts[i - 1].replace(new RegExp("\\n+$", "g"), "");
        full = { index: i, paragraphIndex: i, paragraphCount: count, text: fastText, preview: fastText.slice(0, 240), range: null, styleName: "", indexSource: "content-text-split" };
      } else {
        full = lightweight ? wpsConnectorWppParagraphLightItem(i, { fields, needRange: fieldsNeedRange,paragraphs,count }) : wpsConnectorWppParagraphItem(i, fullOptions);
      }
    }
    catch (error) { unreadableCount++;full={index:i,paragraphIndex:i,paragraphCount:count,text:null,preview:null,range:null,styleName:"",error:{message:error.message||String(error)}}; }
    lastIndex = i;
    if (rangeMode === "text") {
      if (!full.range) continue;
      const rangeEnd = full.range.normalizedEnd ?? full.range.nativeEnd;
      const rangeStart = full.range.normalizedStart ?? full.range.nativeStart;
      if (start !== null && rangeEnd < start) continue;
      if (end !== null && rangeStart > end) continue;
    }
    const item = { index: full.index, paragraphIndex: full.paragraphIndex, paragraphCount: full.paragraphCount, text: full.text, preview: full.preview, range: full.range, styleName: full.styleName, isInsideTable: full.isInsideTable, tableIndex: full.tableIndex, cellRow: full.cellRow, cellColumn: full.cellColumn, indexSource: full.indexSource || "native",...(full.error?{error:full.error}:{}) };
    if (includeFormatSummary && !lightweight) item.formatSummary = full.formatSummary;
    if (fields) {
      const light = full.error?{index:i,error:full.error}:{};
      for (const field of fields) {
        if (field === "index") light.index = item.index;
        else if (field === "paragraphIndex") light.paragraphIndex = item.paragraphIndex;
        else if (field === "text") light.text = item.text;
        else if (field === "preview") light.preview = item.preview;
        else if (field === "range") light.range = item.range;
        else if (field === "style" || field === "styleName") light.styleName = item.styleName;
        else if (field === "formatSummary") light.formatSummary = item.formatSummary;
        else if (Object.prototype.hasOwnProperty.call(item, field)) light[field] = item[field];
      }
      items.push(light);
    } else {
      items.push(item);
    }
  }
  const nextStartIndex = lastIndex < Math.min(count, endIndex) ? lastIndex + 1 : null;
  return { host: "wpp", paragraphCount: count, count: items.length, startIndex, endIndex, maxCount, maxMs, elapsedMs: Date.now() - started, nextStartIndex, truncated: nextStartIndex !== null, stoppedByTimeout, coverage:{complete:nextStartIndex===null&&unreadableCount===0,examined:Math.max(0,lastIndex-startIndex+1),unreadable:unreadableCount,remaining:Math.max(0,Math.min(count,endIndex)-lastIndex),softBudgetExceeded:Date.now()-started>maxMs}, lightweight, fastPath: Boolean(fastPartTexts), ...(fastPathReason ? { fastPathReason, fallbackReason: fastPathReason } : {}), ...(fastPathProof ? { fastPathProof } : {}), paragraphs: items };
}
function wpsConnectorWppGetParagraphRange(input = {}) {
  const item = wpsConnectorWppParagraphItem(input.index);
  return { host: "wpp", paragraphIndex: item.paragraphIndex, affectedRange: item.range, resolvedTextPreview: item.preview, styleName: item.styleName, isInsideTable: item.isInsideTable, tableIndex: item.tableIndex, cellRow: item.cellRow, cellColumn: item.cellColumn };
}
function wpsConnectorWppFindBlock(input = {}) {
  const anchorText = String(input.anchorText || "").trim();
  if (!anchorText) wpsConnectorFail("INVALID_ARGUMENT", "anchorText is required.", { field: "anchorText" });
  const options = input.options || {};
  const blockType = options.blockType || "paragraph";
  const paragraphs = wpsConnectorWppListParagraphs({ maxCount: 2000 }).paragraphs;
  const match = paragraphs.find((p) => options.matchWholeParagraph ? p.text.trim() === anchorText : p.text.includes(anchorText));
  if (!match) wpsConnectorFail("BLOCK_NOT_FOUND", "Block anchor not found: " + anchorText, { anchorText, blockType });
  if (blockType === "table") {
    const tables = wpsConnectorApp().ActiveDocument?.Tables;
    const tableCount = Number(wpsConnectorSafeGet(tables, "Count") || 0);
    for (let i = 1; i <= tableCount; i += 1) {
      const range = tables.Item(i).Range;
      const text = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(range?.Text));
      if (text.includes(anchorText)) return { host: "wpp", found: true, blockType: "table", tableIndex: i, affectedParagraphIndex: match.paragraphIndex, affectedRange: wpsConnectorWppRangeDetails(range), resolvedTextPreview: text.slice(0, 500), exactMatch: true };
    }
  }
  const following = Math.max(0, Number(options.includeFollowingParagraphs || 0));
  let endIndex = Math.min(paragraphs.length, match.paragraphIndex + following);
  if (options.stopAtNextAnchor) {
    const anchorPattern = new RegExp("^\\s*(Q[A-Z]-\\d+|【.+?】|第[一二三四五六七八九十]+部分)");
    for (let i = match.paragraphIndex + 1; i <= endIndex; i += 1) {
      const text = paragraphs[i - 1]?.text || "";
      if (anchorPattern.test(text)) { endIndex = i - 1; break; }
    }
  }
  const startRange = wpsConnectorWppParagraphRange(match.paragraphIndex).range;
  const endRange = wpsConnectorWppParagraphRange(endIndex).range;
  const nativeStart = Number(wpsConnectorSafeGet(startRange, "Start"));
  const nativeEnd = Number(wpsConnectorSafeGet(endRange, "End"));
  const document = wpsConnectorApp().ActiveDocument;
  const range = document.Range(nativeStart, nativeEnd);
  const details = wpsConnectorWppRangeDetails(range);
  return { host: "wpp", found: true, blockType, anchorText, affectedParagraphIndex: match.paragraphIndex, startParagraphIndex: match.paragraphIndex, endParagraphIndex: endIndex, affectedRange: details, resolvedTextPreview: details.text.slice(0, 500), exactMatch: details.text.includes(anchorText), hostAcceptedFields: [], hostRejectedFields: [] };
}
function wpsConnectorWppEditableParagraphRange(index) {
  const info = wpsConnectorWppParagraphRange(index);
  const range = info.range;
  let editRange = null;
  try { editRange = typeof range.Duplicate === "function" ? range.Duplicate() : range.Duplicate; } catch {}
  if (!editRange) {
    const start = Number(wpsConnectorSafeGet(range, "Start"));
    const end = Number(wpsConnectorSafeGet(range, "End"));
    editRange = wpsConnectorApp().ActiveDocument.Range(start, Math.max(start, end - 1));
  }
  const end = Number(wpsConnectorSafeGet(editRange, "End"));
  const start = Number(wpsConnectorSafeGet(editRange, "Start"));
  if (Number.isFinite(start) && Number.isFinite(end) && end > start) { try { editRange.End = end - 1; } catch {} }
  return { ...info, editRange };
}
function wpsConnectorWppReplaceParagraph(input = {}) {
  if (input.text === undefined || input.text === null) wpsConnectorFail("INVALID_ARGUMENT", "text is required.", { field: "text" });
  const before = wpsConnectorWppParagraphItem(input.index);
  if (input.expectedText !== undefined && input.expectedText !== null) wpsConnectorWppAssertExpectedParagraphText(input.index, input.expectedText);
  const { paragraphIndex, editRange } = wpsConnectorWppEditableParagraphRange(input.index);
  try { editRange.Text = String(input.text); } catch (error) { wpsConnectorFail("PARAGRAPH_REPLACE_FAILED", "WPS Writer failed to replace paragraph.", { index: paragraphIndex, hostMessage: error.message }); }
  const after = wpsConnectorWppParagraphItem(paragraphIndex);
  return { host: "wpp", applied: true, exactMatch: after.text === String(input.text), affectedParagraphIndex: paragraphIndex, affectedRange: after.range, beforeText: before.text, afterText: after.text, resolvedTextPreview: after.preview, hostAcceptedFields: ["text"], hostRejectedFields: [] };
}
function wpsConnectorWppSelectedParagraphRangeInfo() {
  const selectionParagraphs = wpsConnectorApp().Selection?.Paragraphs;
  let selectedParagraph = null;
  try { selectedParagraph = selectionParagraphs?.Item(1); } catch {}
  const selectedRange = selectedParagraph?.Range;
  if (!selectedRange) {
    const details = wpsConnectorWppRangeDetails(wpsConnectorWppSelectionRange());
    if (!details.paragraphIndex) wpsConnectorFail("PARAGRAPH_NOT_FOUND", "Current selection is not inside a paragraph.", details);
    return { paragraphIndex: details.paragraphIndex, range: wpsConnectorWppParagraphRange(details.paragraphIndex).range, details };
  }
  const selectedStart = Number(wpsConnectorSafeGet(selectedRange, "Start"));
  const selectedEnd = Number(wpsConnectorSafeGet(selectedRange, "End"));
  const paragraphs = wpsConnectorWppParagraphs();
  const count = Number(wpsConnectorSafeGet(paragraphs, "Count") || 0);
  let overlapMatch = null;
  for (let i = 1; i <= count; i += 1) {
    let range = null;
    try { range = paragraphs.Item(i).Range; } catch { continue; }
    const start = Number(wpsConnectorSafeGet(range, "Start"));
    const end = Number(wpsConnectorSafeGet(range, "End"));
    if (!Number.isFinite(start) || !Number.isFinite(end)) continue;
    if (start === selectedStart && end === selectedEnd) return { paragraphIndex: i, range, details: wpsConnectorWppRangeDetails(range) };
    const overlaps = Number.isFinite(selectedStart) && Number.isFinite(selectedEnd) && end > selectedStart && start < selectedEnd;
    if (overlaps && !overlapMatch) overlapMatch = { paragraphIndex: i, range, details: wpsConnectorWppRangeDetails(range) };
  }
  if (overlapMatch) return overlapMatch;
  const details = wpsConnectorWppRangeDetails(selectedRange);
  if (!details.paragraphIndex) wpsConnectorFail("PARAGRAPH_NOT_FOUND", "Current selection paragraph could not be matched.", { selectedStart, selectedEnd });
  return { paragraphIndex: details.paragraphIndex, range: selectedRange, details };
}
function wpsConnectorWppCurrentParagraphIndex() {
  return wpsConnectorWppSelectedParagraphRangeInfo().paragraphIndex;
}
function wpsConnectorWppReplaceCurrentParagraph(input = {}) { return wpsConnectorWppReplaceParagraph({ index: wpsConnectorWppCurrentParagraphIndex(), text: input.text }); }
function wpsConnectorWppReplaceBlock(input = {}) {
  const block = wpsConnectorWppFindBlock({ anchorText: input.anchorText, options: input.options || {} });
  if (block.blockType === "paragraph" && block.startParagraphIndex === block.endParagraphIndex) return wpsConnectorWppReplaceParagraph({ index: block.affectedParagraphIndex, text: input.text });
  const range = wpsConnectorApp().ActiveDocument.Range(block.affectedRange.nativeStart, Math.max(block.affectedRange.nativeStart, block.affectedRange.nativeEnd - 1));
  const beforeText = block.affectedRange.text.replace(new RegExp("\\n+$", "g"), "");
  try { range.Text = String(input.text); } catch (error) { wpsConnectorFail("BLOCK_REPLACE_FAILED", "WPS Writer failed to replace block.", { anchorText: input.anchorText, hostMessage: error.message }); }
  return { host: "wpp", applied: true, exactMatch: true, affectedParagraphIndex: block.affectedParagraphIndex, affectedRange: block.affectedRange, beforeText, afterText: String(input.text), resolvedTextPreview: String(input.text).slice(0, 500), hostAcceptedFields: ["text"], hostRejectedFields: [] };
}
function wpsConnectorWppInsertTextAtParagraph(input = {}, position = "after") {
  if (input.text === undefined || input.text === null) wpsConnectorFail("INVALID_ARGUMENT", "text is required.", { field: "text" });
  const { paragraphIndex, range } = wpsConnectorWppParagraphRange(input.index);
  const native = position === "before" ? Number(wpsConnectorSafeGet(range, "Start")) : Number(wpsConnectorSafeGet(range, "End"));
  const insertRange = wpsConnectorApp().ActiveDocument.Range(native, native);
  const text = String(input.text);
  try { insertRange.InsertBefore(position === "before" ? text + "\r" : "\r" + text); } catch (error) { wpsConnectorFail("PARAGRAPH_INSERT_FAILED", "WPS Writer failed to insert text around paragraph.", { index: paragraphIndex, position, hostMessage: error.message }); }
  return { host: "wpp", applied: true, exactMatch: true, affectedParagraphIndex: paragraphIndex, position, affectedRange: wpsConnectorWppRangeDetails(insertRange), resolvedTextPreview: text.slice(0, 500), hostAcceptedFields: ["text"], hostRejectedFields: [] };
}
function wpsConnectorWppInsertTableAtParagraph(input = {}, position = "after") {
  const { paragraphIndex, range } = wpsConnectorWppParagraphRange(input.index);
  const native = position === "before" ? Number(wpsConnectorSafeGet(range, "Start")) : Number(wpsConnectorSafeGet(range, "End"));
  const insertRange = wpsConnectorApp().ActiveDocument.Range(native, native);
  try { insertRange.Select(); } catch (error) { wpsConnectorFail("PARAGRAPH_INSERT_FAILED", "WPS Writer failed to select paragraph insertion point.", { index: paragraphIndex, position, hostMessage: error.message }); }
  const result = wpsConnectorWppInsertTable(input);
  return { ...result, applied: true, exactMatch: true, affectedParagraphIndex: paragraphIndex, position, affectedRange: wpsConnectorWppRangeDetails(insertRange), hostAcceptedFields: ["table"], hostRejectedFields: [] };
}

function wpsConnectorWppTextPreview(text, start, end, radius = 40) {
  const previewStart = Math.max(0, start - radius);
  const previewEnd = Math.min(text.length, end + radius);
  return { before: text.slice(previewStart, start), match: text.slice(start, end), after: text.slice(end, previewEnd), previewStart, previewEnd };
}
function wpsConnectorWppIsWholeWord(text, start, end) {
  const isWord = (ch) => /[A-Za-z0-9_]/.test(ch || "");
  return !isWord(text[start - 1]) && !isWord(text[end]);
}
function wpsConnectorWppFindText(input = {}) {
  if (input.preferNormalized !== true) {
    const found = wpsConnectorWppFindNativeText(input);
    return { host: "wpp", query: found.query, count: found.count, truncated: found.truncated, textModel: found.textModel, viewMode: input.viewMode || "includeRevisions", revisionState: wpsConnectorWppRevisionState(), attempts: found.attempts, results: found.results.map(wpsConnectorWppPublicTextTarget) };
  }
  const query = String(input.query || "");
  if (!query) wpsConnectorFail("INVALID_ARGUMENT", "query is required.", { field: "query" });
  const maxResults = input.maxResults === undefined ? 50 : wpsConnectorInteger(input.maxResults, "maxResults", 1);
  const model = wpsConnectorWppTextModel();
  const haystack = input.matchCase ? model.text : model.text.toLowerCase();
  const needle = input.matchCase ? query : query.toLowerCase();
  const results = [];
  let pos = 0;
  while (results.length < maxResults) {
    const index = haystack.indexOf(needle, pos);
    if (index < 0) break;
    const end = index + query.length;
    if (!input.matchWholeWord || wpsConnectorWppIsWholeWord(model.text, index, end)) {
      const nativeStart = wpsConnectorWppNativeEnd(model, index);
      const nativeEnd = wpsConnectorWppNativeEnd(model, end);
      const range = model.document.Range(nativeStart, nativeEnd);
      const rangeId = wpsConnectorWppRegisterRange(range, "find");
      results.push({ index: results.length + 1, text: model.text.slice(index, end), rangeId, start: index, end, normalizedStart: index, normalizedEnd: end, nativeStart, nativeEnd, exactMatch: true, preview: wpsConnectorWppTextPreview(model.text, index, end) });
    }
    pos = Math.max(index + 1, end);
  }
  return { host: "wpp", query, count: results.length, truncated: results.length >= maxResults, textModel: "normalized-wps-range-v1", results };
}
function wpsConnectorWppRangeDuplicate(range) {
  try {
    const duplicate = wpsConnectorMember(range, "Duplicate");
    if (duplicate) return duplicate;
  } catch {}
  const document = wpsConnectorApp().ActiveDocument;
  const start = Number(wpsConnectorMember(range, "Start"));
  const end = Number(wpsConnectorMember(range, "End"));
  if (document?.Range && Number.isFinite(start) && Number.isFinite(end)) return document.Range(start, end);
  return null;
}
function wpsConnectorWppPublicTextTarget(target) {
  return Object.fromEntries(Object.entries({ ...target, range: undefined, rangeId: target.range ? wpsConnectorWppRegisterRange(target.range, "find") : target.rangeId }).filter(([, value]) => value !== undefined));
}
function wpsConnectorWppFindNativeText(input = {}) {
  const query = String(input.query ?? input.findText ?? "");
  if (!query) wpsConnectorFail("INVALID_ARGUMENT", "query is required.", { field: "query" });
  const maxResults = input.maxResults === undefined ? 1000 : wpsConnectorInteger(input.maxResults, "maxResults", 1);
  return wpsConnectorWppWithRevisionView(input.viewMode, () => {
    const document = wpsConnectorApp().ActiveDocument;
    const content = document?.Content || document?.Range?.();
    if (!document || !content) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer document range is not available.");
    const contentEnd = Number(wpsConnectorMember(content, "End"));
    const results = [];
    const attempts = [];
    let searchRange = wpsConnectorWppRangeDuplicate(content) || content;
    for (let guard = 0; guard < maxResults + 20 && results.length < maxResults; guard += 1) {
      const find = searchRange?.Find;
      if (!find) break;
      try {
        try { find.ClearFormatting?.(); } catch {}
        try { find.Text = query; } catch {}
        try { find.Forward = true; } catch {}
        try { find.Wrap = 0; } catch {}
        try { find.MatchCase = Boolean(input.matchCase); } catch {}
        try { find.MatchWholeWord = Boolean(input.matchWholeWord); } catch {}
        let found = false;
        try { found = Boolean(find.Execute()); } catch (error) {
          attempts.push({ label: "Find.Execute()", error: error.message || String(error) });
          try { found = Boolean(find.Execute(query)); } catch (error2) { attempts.push({ label: "Find.Execute(query)", error: error2.message || String(error2) }); }
        }
        if (!found) break;
        const matchRange = wpsConnectorWppRangeDuplicate(searchRange) || searchRange;
        const nativeStart = Number(wpsConnectorMember(matchRange, "Start"));
        const nativeEnd = Number(wpsConnectorMember(matchRange, "End"));
        const text = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(matchRange.Text));
        const exactMatch = input.matchCase ? text === query : text.toLowerCase() === query.toLowerCase();
        results.push({ index: results.length + 1, text, start: null, end: null, normalizedStart: null, normalizedEnd: null, nativeStart, nativeEnd, range: matchRange, exactMatch, textModel: "native-wps-find-v2", preview: { before: "", match: text, after: "" } });
        const nextStart = Math.max(nativeEnd, nativeStart + 1);
        if (!Number.isFinite(nextStart) || !Number.isFinite(contentEnd) || nextStart >= contentEnd) break;
        searchRange = document.Range(nextStart, contentEnd);
      } catch (error) {
        attempts.push({ label: "native-find-loop", error: error.message || String(error) });
        break;
      }
    }
    return { query, count: results.length, truncated: results.length >= maxResults, textModel: "native-wps-find-v2", results, attempts };
  });
}
function wpsConnectorWppTextTargets(input = {}) {
  const query = String(input.query ?? input.findText ?? "");
  const field = input.query !== undefined ? "query" : "findText";
  if (!query) wpsConnectorFail("INVALID_ARGUMENT", `${field} is required.`, { field });
  const found = input.preferNormalized === true ? wpsConnectorWppFindText({ query, matchCase: input.matchCase, matchWholeWord: input.matchWholeWord, maxResults: input.maxResults || 1000 }) : wpsConnectorWppFindNativeText({ query, matchCase: input.matchCase, matchWholeWord: input.matchWholeWord, maxResults: input.maxResults || 1000 });
  if (!found.results.length) wpsConnectorFail("TEXT_NOT_FOUND", "Text not found: " + query, { query });
  const occurrence = input.occurrence === undefined ? "first" : input.occurrence;
  if (occurrence === "all") return { query, targets: found.results, count: found.results.length, truncated: found.truncated === true };
  if (occurrence === "last") return { query, targets: [found.results[found.results.length - 1]], count: found.results.length, truncated: found.truncated === true };
  if (occurrence === "first") return { query, targets: [found.results[0]], count: found.results.length, truncated: found.truncated === true };
  const wanted = occurrence === "index" ? wpsConnectorInteger(input.index, "index", 1) : wpsConnectorInteger(occurrence, "occurrence", 1);
  if (wanted > found.results.length) wpsConnectorFail("TEXT_NOT_FOUND", "Text occurrence not found: " + wanted, { query, occurrence: wanted, count: found.results.length });
  return { query, targets: [found.results[wanted - 1]], count: found.results.length, truncated: found.truncated === true };
}
function wpsConnectorWppMathIntervals(document, contentStart, contentText = null) {
  try {
    const maths = document?.OMaths;
    if (!maths) return { reason: "omaths-missing" };
    const count = Number(wpsConnectorSafeGet(maths, "Count") || 0);
    if (!count) return { reason: "omaths-count-0" };
    if (count > 200) return { reason: `omaths-too-many:${count}` };
    const intervals = [];
    const breaks = [];
    for (let i = 1; i <= count; i += 1) {
      let math;
      try { math = maths.Item(i); } catch (error) { return { reason: `omaths-item-failed:${i}:${error.message || String(error)}` }; }
      const range = math?.Range;
      const start = Number(wpsConnectorSafeGet(range, "Start"));
      const end = Number(wpsConnectorSafeGet(range, "End"));
      if (!Number.isFinite(start) || !Number.isFinite(end) || end <= start) return { reason: `omaths-range-invalid:${i}:${start}:${end}` };
      // Native Range positions include field-code characters that never appear
      // in Content.Text, so measure the normalized prefix instead of assuming
      // that a native offset is also a text index.
      const startText = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(document.Range(contentStart, start).Text));
      const endText = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(document.Range(contentStart, end).Text));
      const a = startText.length;
      let b = endText.length;
      if (!Number.isFinite(a) || !Number.isFinite(b) || b < a) return { reason: `omaths-prefix-invalid:${i}:${a}:${b}` };
      // WPS OMath.Range can include the host paragraph mark. That break is a
      // real paragraph boundary, not an internal formula line break.
      while (b > a && endText[b - 1] === "\n") b -= 1;
      intervals.push([a, b]);
      if (typeof contentText === "string") {
        const mathText = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(range.Text));
        const leadingNewlines = (mathText.match(/^\n*/) || [""])[0].length;
        const formulaText = mathText.slice(leadingNewlines).replace(/\n+$/, "");
        if (formulaText) {
          let offset = a + leadingNewlines;
          if (contentText.slice(offset, offset + formulaText.length) !== formulaText) {
            offset = -1;
            for (let p = Math.max(0, a - 6); p <= Math.min(contentText.length, a + 6); p += 1) {
              if (contentText.slice(p, p + formulaText.length) === formulaText) { offset = p; break; }
            }
          }
          if (offset >= 0) {
            for (let j = 0; j < formulaText.length; j += 1) {
              if (formulaText[j] === "\n") breaks.push(offset + j);
            }
          }
        }
      }
    }
    return { intervals, breaks };
  } catch (error) {
    return { reason: `omaths-error:${error.message || String(error)}` };
  }
}
function wpsConnectorWppReplacementTargets(input = {}) {
  const findText = String(input.findText || "");
  if (!findText) wpsConnectorFail("INVALID_ARGUMENT", "findText is required.", { field: "findText" });
  return wpsConnectorWppTextTargets(input).targets;
}
let wpsConnectorWppRevisionProbeCache = null;

function wpsConnectorWppProbeFinalViewReadback(input = {}) {
  const app = wpsConnectorApp();
  const originalDocument = app?.ActiveDocument;
  const cacheKey = String(wpsConnectorSafeGet(app, "Build") || wpsConnectorSafeGet(app, "Version") || "unknown");
  if (input.forceRevisionProbe !== true && wpsConnectorWppRevisionProbeCache && wpsConnectorWppRevisionProbeCache.key === cacheKey) {
    return { ...wpsConnectorWppRevisionProbeCache.result, cached: true };
  }
  const unsupported = (reason, extra = {}) => ({ supported: false, reason, probeText: "", readbackText: "", cacheKey, closed: false, restored: false, ...extra });
  if (typeof originalDocument?.Activate !== "function") return unsupported("active-document-restore-unavailable");
  let temp = null;
  try { temp = app.Documents.Add(); } catch (error) { return unsupported(`temp-document-create-failed:${error.message || String(error)}`); }
  if (!temp) return unsupported("temp-document-create-failed:empty");
  const probeOriginal = "ZZPROBE-A";
  const probeReplacement = "ZZPROBE-B";
  let probe = null;
  let closed = false;
  let restored = false;
  try {
    temp.TrackRevisions = true;
    const content = temp.Content || temp.Range?.();
    if (!content) throw new Error("temp document content is not available");
    content.Text = probeOriginal;
    const baseline = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(content.Text));
    content.Text = probeReplacement;
    const after = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(content.Text));
    probe = { baseline, after, supported: baseline.includes(probeOriginal) && after.includes(probeReplacement) && !after.includes(probeOriginal) };
  } catch (error) {
    probe = { baseline: "", after: "", supported: false, reason: `probe-write-failed:${error.message || String(error)}` };
  } finally {
    try { temp.Saved = true; } catch {}
    try { temp.Close(0); closed = true; } catch { closed = false; }
    try { originalDocument.Activate(); restored = true; } catch { restored = false; }
  }
  const result = probe.supported && closed && restored
    ? { supported: true, reason: "probe-passed", probeText: probe.baseline, readbackText: probe.after, cacheKey, closed, restored }
    : { supported: false, reason: probe.reason || (!closed ? "temp-close-failed" : !restored ? "active-document-restore-failed" : "probe-readback-unsupported"), probeText: probe.baseline || "", readbackText: probe.after || "", cacheKey, closed, restored };
  wpsConnectorWppRevisionProbeCache = { key: cacheKey, result };
  return { ...result, cached: false };
}

function wpsConnectorWppRequireVerifiableRevisionMode(input = {}) {
  const revisionState = wpsConnectorWppRevisionState();
  if (!revisionState.trackChangesState) {
    return { tracking: false, probe: null, revisionState, readModel: () => wpsConnectorWppTextModel() };
  }
  const probe = wpsConnectorWppProbeFinalViewReadback(input);
  if (!probe.supported) {
    wpsConnectorFail("REVISION_VIEW_UNVERIFIABLE", "TrackRevisions is enabled and this host cannot read the final visible text after an edit, so the request was refused before any search or write.", { probe, revisionState });
  }
  return { tracking: true, probe, revisionState, readModel: () => wpsConnectorWppWithRevisionView("final", () => wpsConnectorWppTextModel()) };
}

function wpsConnectorWppCountOccurrences(text, needle, matchCase = false) {
  const target = String(needle || "");
  if (!target) return 0;
  const haystack = matchCase ? String(text || "") : String(text || "").toLowerCase();
  const wanted = matchCase ? target : target.toLowerCase();
  let count = 0;
  let cursor = 0;
  for (;;) {
    const index = haystack.indexOf(wanted, cursor);
    if (index < 0) break;
    count += 1;
    cursor = index + wanted.length;
  }
  return count;
}

function wpsConnectorWppContextCheck(expectedText, actualText, start, end, radius = 20) {
  const leftStart = Math.max(0, start - radius);
  const rightEnd = Math.min(expectedText.length, end + radius);
  const expectedLeft = expectedText.slice(leftStart, start);
  const actualLeft = actualText.slice(leftStart, start);
  const expectedRight = expectedText.slice(end, rightEnd);
  const actualRight = actualText.slice(end, rightEnd);
  return { leftStart, start, end, rightEnd, expectedLeft, actualLeft, expectedRight, actualRight, ok: expectedLeft === actualLeft && expectedRight === actualRight };
}

function wpsConnectorWppVerifyReplacements({ beforeText, applied = [], itemMeta = [], readModel, plannedCount = 0, afterRead = null }) {
  const diffs = [];
  const contextChecks = [];
  const countChecks = [];
  let mismatchCount = 0;
  const pushDiff = (diff) => { mismatchCount += 1; if (diffs.length < 20) diffs.push(diff); };
  const unknown = (code, message) => ({
    status: "unknown", ok: false, expectedCount: plannedCount, checkedCount: 0, mismatchCount: 0,
    diffs: [], truncated: false, contextChecks, countChecks, error: { code, message },
  });
  let expected = String(beforeText || "");
  const inserted = [];
  for (const entry of applied) {
    const s = entry.normalizedStart;
    const beforeNormalized = wpsConnectorWppNormalizeRangeText(entry.before);
    const e = s + beforeNormalized.length;
    if (!Number.isFinite(s) || !Number.isFinite(e)) return unknown("VERIFICATION_OFFSETS_UNAVAILABLE", `Replacement offsets are not available: start=${s}, end=${e}`);
    if (s < 0 || e > expected.length || e < s) return unknown("VERIFICATION_OFFSETS_OUT_OF_BOUNDS", `Replacement offsets out of document bounds: start=${s}, end=${e}, length=${expected.length}`);
    const replacementText = wpsConnectorWppNormalizeRangeText(entry.replaceText);
    expected = expected.slice(0, s) + replacementText + expected.slice(e);
    inserted.push({ entry, s, e, originalLength: e - s, beforeNormalized, replacementText });
  }
  let actual;
  try { actual = readModel().text; } catch (error) {
    return unknown(error.code || "VERIFICATION_READ_FAILED", error.message || String(error));
  }
  if (expected !== actual) {
    let first = 0;
    while (first < expected.length && first < actual.length && expected[first] === actual[first]) first += 1;
    pushDiff({
      field: "documentText", expectedLength: expected.length, actualLength: actual.length, firstDifference: first,
      expectedPreview: expected.slice(Math.max(0, first - 20), first + 40),
      actualPreview: actual.slice(Math.max(0, first - 20), first + 40),
    });
  }
  const ascending = inserted.slice().sort((a, b) => a.s - b.s);
  let shift = 0;
  let checkedCount = 0;
  for (const record of ascending) {
    const finalStart = record.s + shift;
    const finalEnd = finalStart + record.replacementText.length;
    const finalText = actual.slice(finalStart, finalEnd);
    const ok = finalText === record.replacementText;
    checkedCount += 1;
    if (!ok) pushDiff({ field: "item", itemIndex: record.entry.itemIndex, opId: record.entry.opId, finalStart, expected: record.replacementText, actual: finalText });
    const context = wpsConnectorWppContextCheck(expected, actual, finalStart, finalEnd, 20);
    contextChecks.push({ itemIndex: record.entry.itemIndex, opId: record.entry.opId, ok: context.ok, leftStart: context.leftStart, start: context.start, end: context.end, rightEnd: context.rightEnd, expectedLeft: context.expectedLeft, actualLeft: context.actualLeft, expectedRight: context.expectedRight, actualRight: context.actualRight });
    if (!context.ok) pushDiff({ field: "context", itemIndex: record.entry.itemIndex, opId: record.entry.opId, finalStart, finalEnd, expectedLeft: context.expectedLeft, actualLeft: context.actualLeft, expectedRight: context.expectedRight, actualRight: context.actualRight });
    if (record.replacementText !== record.beforeNormalized) {
      const residual = actual.slice(finalStart, finalStart + record.beforeNormalized.length);
      if (residual === record.beforeNormalized) pushDiff({ field: "targetResidual", itemIndex: record.entry.itemIndex, opId: record.entry.opId, finalStart, expected: record.beforeNormalized, actual: residual });
    }
    shift += record.replacementText.length - record.originalLength;
  }
  for (const meta of itemMeta) {
    const beforeCount = wpsConnectorWppCountOccurrences(beforeText, meta.findText, meta.matchCase === true);
    const expectedCountAfter = wpsConnectorWppCountOccurrences(expected, meta.findText, meta.matchCase === true);
    const actualCountAfter = wpsConnectorWppCountOccurrences(actual, meta.findText, meta.matchCase === true);
    const ok = expectedCountAfter === actualCountAfter;
    countChecks.push({ itemIndex: meta.index, opId: meta.opId, findText: meta.findText, beforeCount, expectedCountAfter, actualCountAfter, ok });
    if (!ok) pushDiff({ field: "count", itemIndex: meta.index, opId: meta.opId, findText: meta.findText, expected: expectedCountAfter, actual: actualCountAfter });
  }
  let anchorChecks;
  if (typeof afterRead === "function") {
    const extra = afterRead(expected, actual) || {};
    for (const diff of extra.diffs || []) pushDiff(diff);
    for (const check of extra.contextChecks || []) contextChecks.push(check);
    for (const check of extra.countChecks || []) countChecks.push(check);
    if (Array.isArray(extra.anchorChecks)) anchorChecks = extra.anchorChecks;
  }
  if (plannedCount > applied.length) pushDiff({ field: "unapplied", expected: plannedCount, actual: applied.length });
  return {
    status: mismatchCount === 0 ? "passed" : "mismatch",
    ok: mismatchCount === 0,
    expectedCount: plannedCount,
    checkedCount,
    mismatchCount,
    diffs: diffs.slice(0, 20),
    truncated: mismatchCount > 20,
    contextChecks,
    countChecks,
    ...(anchorChecks ? { anchorChecks } : {}),
  };
}

function wpsConnectorWppReplaceText(input = {}) {
  const replaceText = String(input.replaceText ?? "");
  const verifyRequested = input.verifyAfterText === true;
  const revisionGate = verifyRequested ? wpsConnectorWppRequireVerifiableRevisionMode(input) : null;
  const modelBefore = verifyRequested ? revisionGate.readModel() : null;
  const contentStart = modelBefore ? Number(wpsConnectorSafeGet(modelBefore.content, "Start") || 0) : 0;
  const targets = wpsConnectorWppReplacementTargets(input);
  const replacements = [];
  const appliedEntries = [];
  for (const target of [...targets].sort((a, b) => Number(b.nativeStart ?? b.start ?? 0) - Number(a.nativeStart ?? a.start ?? 0))) {
    const resolved = target.range ? wpsConnectorWppResolvedFromRange(target.range, target.text) : wpsConnectorWppResolveRange({ start: target.start, end: target.end });
    if (!resolved.exactMatch) wpsConnectorFail("RANGE_MAPPING_DRIFT", "Resolved range does not match target text.", { target: { ...target, range: undefined }, resolvedText: resolved.resolvedText, attempts: resolved.attempts });
    const before = resolved.resolvedText;
    let normalizedStart = null;
    if (modelBefore) {
      const nativeStart = Number(target.nativeStart ?? resolved.nativeStart);
      if (!Number.isFinite(nativeStart)) wpsConnectorFail("RANGE_MAPPING_DRIFT", "Target range has no usable native offsets.", { target: { ...target, range: undefined } });
      normalizedStart = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(modelBefore.document.Range(contentStart, nativeStart).Text)).length;
    }
    try { resolved.range.Text = replaceText; } catch (error) { wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer text replacement is not available.", { hostMessage: error.message, target: { ...target, range: undefined } }); }
    if (modelBefore) appliedEntries.push({ itemIndex: 0, opId: input.opId, normalizedStart, before, replaceText });
    replacements.unshift({ index: target.index, start: target.start, end: target.end, nativeStart: target.nativeStart, nativeEnd: target.nativeEnd, before, after: replaceText, beforePreview: target.preview });
  }
  let verification = null;
  if (verifyRequested) {
    verification = wpsConnectorWppVerifyReplacements({
      beforeText: modelBefore.text,
      applied: appliedEntries,
      itemMeta: [{ index: 0, opId: input.opId, findText: String(input.findText || ""), replaceText, matchCase: input.matchCase === true, targetCount: appliedEntries.length }],
      readModel: revisionGate.readModel,
      plannedCount: appliedEntries.length,
    });
  }
  return {
    host: "wpp", replaced: replacements.length > 0, replacedCount: replacements.length,
    findText: String(input.findText || ""), replaceText, replacements,
    ...(verification ? { verification } : {}),
  };
}

// RC4: use one proven visible snapshot for simple text rather than repeated native Find/prefix probes.
// Never use the shortcut for fields, tables/cell markers, revisions, hidden offsets, whole-word or non-length-preserving case maps.
function wpsConnectorWppCanUseSnapshotTargets(model,revisionGate,items) {
  if(revisionGate.tracking||revisionGate.revisionState?.revisionCount!==0)return false;
  const end=Number(wpsConnectorMember(model.content,"End"));
  if(!Number.isFinite(end)||end-model.contentStart!==model.raw.length||/[\x07\x13-\x15\uFFFC]/.test(model.raw)||model.raw.length!==model.text.length||model.text.toLowerCase().length!==model.text.length)return false;
  try{if(Number(wpsConnectorMember(wpsConnectorMember(model.document,"Fields"),"Count")||0)>0)return false;}catch{return false;}
  return items.every(item=>typeof item.findText==="string"&&item.findText.length>0&&!/[\r\n]/.test(item.findText)&&!item.matchWholeWord&&item.findText.toLowerCase().length===item.findText.length);
}
function wpsConnectorWppSnapshotTargets(model,item) {
  const query=item.findText, haystack=item.matchCase?model.text:model.text.toLowerCase(), needle=item.matchCase?query:query.toLowerCase();
  const max=item.maxResults===undefined?1000:wpsConnectorInteger(item.maxResults,"maxResults",1);
  const hits=[];let pos=0;
  while(hits.length<max){const start=haystack.indexOf(needle,pos);if(start<0)break;const end=start+query.length;hits.push({index:hits.length+1,start,end,normalizedStart:start,normalizedEnd:end,text:model.text.slice(start,end),nativeStart:model.contentStart+start,nativeEnd:model.contentStart+end,preview:wpsConnectorWppTextPreview(model.text,start,end)});pos=end;}
  if(!hits.length)wpsConnectorFail("TEXT_NOT_FOUND","Text not found in proven snapshot.",{query});
  if(hits.length>=max)wpsConnectorFail("TARGET_SEARCH_INCOMPLETE","Snapshot target search hit maxResults; nothing written.",{query,count:hits.length});
  const occurrence=item.occurrence===undefined?"first":item.occurrence;
  let picked;
  if(occurrence==="all")picked=hits;else if(occurrence==="first")picked=[hits[0]];else if(occurrence==="last")picked=[hits[hits.length-1]];
  else{const wanted=occurrence==="index"?wpsConnectorInteger(item.index,"index",1):wpsConnectorInteger(occurrence,"occurrence",1);if(wanted>hits.length)wpsConnectorFail("TEXT_NOT_FOUND","Requested snapshot occurrence does not exist.",{query,wanted,count:hits.length});picked=[hits[wanted-1]];}
  if(picked.length>20)wpsConnectorFail("PLAN_TEXT_TARGET_LIMIT","Incremental replacement supports at most 20 selected targets per item.");
  return {targets:picked.map(t=>({...t,range:model.document.Range(t.nativeStart,t.nativeEnd)})),truncated:false};
}
async function wpsConnectorWppIncrementalPreflight(input,items,guard,deadline) {
  await guard();const revisionGate=wpsConnectorWppRequireVerifiableRevisionMode(input),model=revisionGate.readModel();
  if(wpsConnectorWppCanUseSnapshotTargets(model,revisionGate,items)){
    const r=wpsConnectorWppReplaceTextBatch({...input,items,verifyAfterBatch:true},{preflightOnly:true,expectedSnapshot:model.text});
    return {...r,groupSize:5,searchMode:"proven_snapshot"};
  }
  // Complex native Find may be expensive. Coordinate all independent item preflights in bounded steps,
  // compare immutable visible snapshots and native positions across the entire plan, then permit writes.
  const counts=[],all=[];const engine=globalThis.ConnectorIncremental;
  for(let i=0;i<items.length;i++){
    await engine.yieldUI();await guard();
    if(Date.now()>=deadline)throw Object.assign(new Error("Writer native preflight budget reached before any write; split this complex plan into smaller reviewed batches."),{code:"PLAN_PREFLIGHT_BUDGET_REACHED"});
    const r=wpsConnectorWppReplaceTextBatch({...input,items:[items[i]],verifyAfterBatch:true},{preflightOnly:true,expectedSnapshot:model.text,forceNativeSearch:true});
    counts.push(r.counts[0]);all.push(...r.targets.map(t=>({...t,index:i})));
  }
  all.sort((a,b)=>a.start-b.start);for(let i=1;i<all.length;i++)if(all[i].start<all[i-1].end)wpsConnectorFail("OVERLAPPING_REPLACEMENTS","Cross-item native positions overlap; nothing written.");
  return {ok:true,snapshot:model.text,counts,groupSize:1,searchMode:"bounded_native_find"};
}
function wpsConnectorWppReplaceTextBatch(input = {}, control = null) {
  const started = Date.now();
  const items = Array.isArray(input.items) ? input.items : [];
  if (!items.length) wpsConnectorFail("INVALID_ARGUMENT", "items is required and must contain at least one replacement.", { field: "items" });
  // Revision gate runs before any search or write. TrackRevisions is never toggled:
  // if the final visible text cannot be read back, the batch is refused outright.
  const revisionGate = wpsConnectorWppRequireVerifiableRevisionMode(input);
  const readModel = revisionGate.readModel;
  const modelBefore = readModel();
  if (control?.expectedSnapshot !== undefined && modelBefore.text !== control.expectedSnapshot) wpsConnectorFail("PLAN_TARGET_CHANGED", "Writer document changed since the last checkpoint.");
  const contentStart = Number(wpsConnectorSafeGet(modelBefore.content, "Start") || 0);
  const fast=Boolean(control&&!control.forceNativeSearch&&wpsConnectorWppCanUseSnapshotTargets(modelBefore,revisionGate,items));
  const planned = [];
  const itemMeta = [];
  // Preflight: resolve every target before the first write. Any failure means zero writes.
  for (let itemIndex = 0; itemIndex < items.length; itemIndex += 1) {
    const item = items[itemIndex] || {};
    const findText = String(item.findText || "");
    if (!findText) wpsConnectorFail("INVALID_ARGUMENT", "items[].findText is required.", { field: "items[].findText", itemIndex });
    const replaceText = String(item.replaceText ?? "");
    const found = fast?wpsConnectorWppSnapshotTargets(modelBefore,item):wpsConnectorWppTextTargets({ ...item, query: findText, maxResults: item.maxResults || 1000 });
    if (found.truncated) {
      wpsConnectorFail("TARGET_SEARCH_INCOMPLETE", "Target search hit maxResults, so completeness cannot be proven; nothing was written.", { itemIndex, opId: item.opId, findText, maxResults: item.maxResults || 1000, count: found.count });
    }
    const targets = found.targets;
    if(control&&item.expectedCount!==undefined&&(!Number.isInteger(item.expectedCount)||item.expectedCount!==targets.length))wpsConnectorFail("EXPECTED_COUNT_MISMATCH","Requested target count differs from observed count; nothing written.",{itemIndex,expectedCount:item.expectedCount,actualCount:targets.length});
    itemMeta.push({ index: itemIndex, opId: item.opId, findText, replaceText, matchCase: item.matchCase === true, targetCount: targets.length });
    for (const target of targets) {
      const resolved = target.range ? wpsConnectorWppResolvedFromRange(target.range, target.text) : wpsConnectorWppResolveRange({ start: target.start, end: target.end });
      if (!resolved.exactMatch) {
        wpsConnectorFail("RANGE_MAPPING_DRIFT", "Resolved range does not match target text.", { itemIndex, opId: item.opId, target: { ...target, range: undefined }, resolvedText: resolved.resolvedText, attempts: resolved.attempts });
      }
      const nativeStart = Number(target.nativeStart ?? resolved.nativeStart);
      const nativeEnd = Number(target.nativeEnd ?? resolved.nativeEnd);
      if (!Number.isFinite(nativeStart) || !Number.isFinite(nativeEnd) || nativeEnd < nativeStart) {
        wpsConnectorFail("RANGE_MAPPING_DRIFT", "Target range has no usable native offsets.", { itemIndex, opId: item.opId, nativeStart, nativeEnd });
      }
      // Capture the normalized text position before any write: native Range
      // positions include field-code characters and shift after each edit.
      const normalizedStart = fast&&target.nativeStart===nativeStart?target.normalizedStart:wpsConnectorWppNormalizeRangeText(wpsConnectorCall(modelBefore.document.Range(contentStart, nativeStart).Text)).length;
      planned.push({ itemIndex, opId: item.opId, item, findText, replaceText, target, resolved, nativeStart, nativeEnd, normalizedStart });
    }
  }
  // Descending document order: earlier offsets stay valid while later ones are replaced.
  planned.sort((a, b) => b.nativeStart - a.nativeStart);
  for (let i = 1; i < planned.length; i += 1) {
    if (planned[i].nativeEnd > planned[i - 1].nativeStart) {
      wpsConnectorFail("OVERLAPPING_REPLACEMENTS", "Replacement targets overlap; nothing was written.", {
        first: { itemIndex: planned[i - 1].itemIndex, nativeStart: planned[i - 1].nativeStart, nativeEnd: planned[i - 1].nativeEnd },
        second: { itemIndex: planned[i].itemIndex, nativeStart: planned[i].nativeStart, nativeEnd: planned[i].nativeEnd },
      });
    }
  }
  if (control?.preflightOnly) return { ok: true, snapshot: modelBefore.text, counts: itemMeta.map(item => item.targetCount),targets:planned.map(t=>({start:t.nativeStart,end:t.nativeEnd,index:t.itemIndex})),searchMode:fast?"proven_snapshot":"native_find" };
  if(control?.expectedCounts&&(control.expectedCounts.length!==itemMeta.length||itemMeta.some((item,i)=>item.targetCount!==control.expectedCounts[i])))wpsConnectorFail("EXPECTED_COUNT_MISMATCH","Per-item target counts changed; stopped before writing.");
  if (control?.expectedCount !== undefined && planned.length !== control.expectedCount) wpsConnectorFail("EXPECTED_COUNT_MISMATCH", "Target count changed; stopped before writing.");
  const applied = [];
  const stopped = [];
  let writeError = null;
  for (const entry of planned) {
    const expectedBefore = wpsConnectorWppNormalizeRangeText(entry.resolved.resolvedText);
    let currentText = null;
    try {
      const probeRange = wpsConnectorWppRangeDuplicate(entry.resolved.range) || entry.resolved.range;
      currentText = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(probeRange.Text));
    } catch { currentText = null; }
    if (currentText === null) { stopped.push({ entry, reason: "TARGET_RECONFIRM_FAILED", currentText: null }); break; }
    if (currentText !== expectedBefore) { stopped.push({ entry, reason: "TARGET_CHANGED", currentText }); break; }
    try { entry.resolved.range.Text = entry.replaceText; } catch (error) {
      writeError = {
        code: "HOST_UNSUPPORTED",
        message: "WPS Writer text replacement failed mid-batch; queued writes were not retried.",
        hostMessage: error.message || String(error),
        appliedCount: applied.length,
        failedEntry: { itemIndex: entry.itemIndex, opId: entry.opId, findText: entry.findText, target: { ...entry.target, range: undefined } },
      };
      break;
    }
    applied.push({ ...entry, before: expectedBefore });
  }
  const replacements = applied.slice().sort((a, b) => a.nativeStart - b.nativeStart).map((entry) => ({
    itemIndex: entry.itemIndex, opId: entry.opId, index: entry.target.index,
    nativeStart: entry.nativeStart, nativeEnd: entry.nativeEnd,
    before: entry.before, after: entry.replaceText, beforePreview: entry.target.preview,
  }));
  const itemResults = items.map((item, index) => ({
    index, opId: item?.opId, findText: String(item?.findText || ""), replaceText: String(item?.replaceText ?? ""),
    replacedCount: applied.filter((entry) => entry.itemIndex === index).length,
  }));
  let verification = null, incrementalSnapshot;
  if (input.verifyAfterBatch !== false) {
    if (applied.length || planned.length) {
      verification = wpsConnectorWppVerifyReplacements({
        beforeText: modelBefore.text,
        applied,
        itemMeta,
        readModel,
        plannedCount: planned.length,
        ...(control ? { afterRead: (_expected, actual) => { incrementalSnapshot = actual; return {}; } } : {}),
      });
    }
  }
  const revisionStateAfter = wpsConnectorWppRevisionState();
  const appliedItemCount = itemResults.filter((result) => result.replacedCount > 0).length;
  const interrupted = Boolean(writeError) || stopped.length > 0;
  return {
    host: "wpp", batchId: `wpp-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`,
    status: writeError ? "write_aborted" : stopped.length ? "stopped_before_write" : verification?.ok === false ? "verification_failed" : "completed",
    verifyAfterBatch: input.verifyAfterBatch !== false, searchMode:fast?"proven_snapshot":"native_find",
    revisionMode: {
      trackChangesBefore: revisionGate.revisionState.trackChangesState,
      trackChangesAfter: revisionStateAfter.trackChangesState,
      revisionCountBefore: revisionGate.revisionState.revisionCount,
      revisionCountAfter: revisionStateAfter.revisionCount,
      probe: revisionGate.probe,
      modeChanged: revisionGate.revisionState.trackChangesState !== revisionStateAfter.trackChangesState,
    },
    itemCount: items.length, appliedItemCount,
    replaced: applied.length > 0, replacedCount: applied.length,
    items: itemResults, replacements,
    ...(stopped.length ? { stopped: stopped.map((record) => ({ itemIndex: record.entry.itemIndex, opId: record.entry.opId, findText: record.entry.findText, reason: record.reason, currentText: record.currentText })) } : {}),
    ...(writeError ? { error: writeError } : {}),
    ...(verification ? { verification } : {}),
    blocksOk: !interrupted && itemResults.every((result) => result.replacedCount > 0) && verification?.ok !== false,
    ...(control && verification?.ok === true && !interrupted ? { incrementalSnapshot } : {}),
    timings: { totalMs: Date.now() - started },
  };
}
function wpsConnectorWppSingleTextTarget(input, field) {
  const text = String(input[field] || "");
  if (!text) wpsConnectorFail("INVALID_ARGUMENT", `${field} is required.`, { field });
  const found = wpsConnectorWppFindNativeText({ query: text, occurrence: input.occurrence, matchCase: input.matchCase, matchWholeWord: input.matchWholeWord, maxResults: input.maxResults || 1000, viewMode: input.viewMode || "visibleOnly" });
  if (!found.results.length) wpsConnectorFail("TEXT_NOT_FOUND", "Anchor text not found: " + text, { field, text });
  const occurrence = input.occurrence === undefined ? "first" : input.occurrence;
  if (occurrence === "last") return found.results[found.results.length - 1];
  if (occurrence === "first") return found.results[0];
  const wanted = occurrence === "index" ? wpsConnectorInteger(input.index, "index", 1) : wpsConnectorInteger(occurrence, "occurrence", 1);
  if (wanted > found.results.length) wpsConnectorFail("TEXT_NOT_FOUND", "Anchor occurrence not found: " + wanted, { field, text, occurrence: wanted, count: found.results.length });
  return found.results[wanted - 1];
}
function wpsConnectorWppReplaceBetweenAnchors(input = {}) {
  const replacementText = String(input.replacementText ?? "");
  const started = Date.now();
  const revisionGate = wpsConnectorWppRequireVerifiableRevisionMode(input);
  const readModel = revisionGate.readModel;
  const modelBefore = readModel();
  const contentStart = Number(wpsConnectorSafeGet(modelBefore.content, "Start") || 0);
  const startTarget = wpsConnectorWppSingleTextTarget(input, "startAnchorText");
  const endSearch = { ...input, occurrence: input.endOccurrence || "first", query: input.endAnchorText };
  const endCandidates = wpsConnectorWppFindNativeText({ query: String(input.endAnchorText || ""), matchCase: input.matchCase, matchWholeWord: input.matchWholeWord, maxResults: input.maxResults || 1000, viewMode: input.viewMode || "visibleOnly" }).results
    .filter((item) => Number(item.nativeStart) >= Number(startTarget.nativeEnd));
  if (!endCandidates.length) wpsConnectorFail("TEXT_NOT_FOUND", "End anchor not found after start anchor.", { startAnchorText: input.startAnchorText, endAnchorText: input.endAnchorText, startNativeEnd: startTarget.nativeEnd });
  let endTarget = endCandidates[0];
  if (endSearch.occurrence === "last") endTarget = endCandidates[endCandidates.length - 1];
  else if (endSearch.occurrence !== "first") {
    const wanted = endSearch.occurrence === "index" ? wpsConnectorInteger(input.endIndex || input.index, "endIndex", 1) : wpsConnectorInteger(endSearch.occurrence, "endOccurrence", 1);
    if (wanted > endCandidates.length) wpsConnectorFail("TEXT_NOT_FOUND", "End anchor occurrence not found after start anchor.", { wanted, count: endCandidates.length });
    endTarget = endCandidates[wanted - 1];
  }
  const document = wpsConnectorApp().ActiveDocument;
  const replaceStart = input.includeStart === true ? Number(startTarget.nativeStart) : Number(startTarget.nativeEnd);
  const replaceEnd = input.includeEnd === true ? Number(endTarget.nativeEnd) : Number(endTarget.nativeStart);
  if (!Number.isFinite(replaceStart) || !Number.isFinite(replaceEnd) || replaceEnd < replaceStart) wpsConnectorFail("INVALID_ARGUMENT", "Anchor order is invalid.", { replaceStart, replaceEnd, startTarget: wpsConnectorWppPublicTextTarget(startTarget), endTarget: wpsConnectorWppPublicTextTarget(endTarget) });
  const range = document.Range(replaceStart, replaceEnd);
  const beforeText = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(range.Text));
  const beforeSummary = { length: beforeText.length, start: beforeText.slice(0, 300), end: beforeText.slice(Math.max(0, beforeText.length - 300)) };
  const normalizedStart = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(document.Range(contentStart, replaceStart).Text)).length;
  let writeError = null;
  try { range.Text = replacementText; } catch (error) {
    writeError = { code: "HOST_UNSUPPORTED", message: "WPS Writer anchor replacement is not available.", hostMessage: error.message || String(error) };
  }
  let verification = null;
  if (input.verifyVisibleText !== false) {
    verification = wpsConnectorWppVerifyReplacements({
      beforeText: modelBefore.text,
      applied: writeError ? [] : [{ itemIndex: 0, opId: undefined, normalizedStart, before: beforeText, replaceText: replacementText }],
      itemMeta: [{ index: 0, opId: undefined, findText: beforeText, replaceText: replacementText, matchCase: false, targetCount: 1 }],
      readModel,
      plannedCount: 1,
      afterRead: (expectedText, actualText) => {
        const matchCase = input.matchCase === true;
        const anchorChecks = [];
        const diffs = [];
        for (const anchor of [String(input.startAnchorText || ""), String(input.endAnchorText || "")]) {
          if (!anchor) continue;
          const expectedCount = wpsConnectorWppCountOccurrences(expectedText, anchor, matchCase);
          const actualCount = wpsConnectorWppCountOccurrences(actualText, anchor, matchCase);
          const ok = expectedCount === actualCount;
          anchorChecks.push({ anchor, expectedCount, actualCount, ok });
          if (!ok) diffs.push({ field: "anchor", anchor, expected: expectedCount, actual: actualCount });
        }
        return { anchorChecks, diffs };
      },
    });
  }
  const affectedRange = wpsConnectorWppResolvedFromRange(document.Range(replaceStart, Math.max(replaceStart, replaceStart + replacementText.length)), replacementText);
  return {
    host: "wpp", replaced: !writeError,
    startAnchor: wpsConnectorWppPublicTextTarget(startTarget), endAnchor: wpsConnectorWppPublicTextTarget(endTarget),
    includeStart: input.includeStart === true, includeEnd: input.includeEnd === true,
    affectedNativeRange: { nativeStart: replaceStart, nativeEnd: replaceEnd },
    beforeSummary, replacementLength: replacementText.length,
    affectedRange: { rangeId: wpsConnectorWppRegisterRange(affectedRange.range, "replace-between"), nativeStart: affectedRange.nativeStart, nativeEnd: affectedRange.nativeEnd, resolvedText: affectedRange.resolvedText, exactMatch: affectedRange.exactMatch },
    ...(writeError ? { error: writeError } : {}),
    ...(verification ? { verification } : {}),
    elapsedMs: Date.now() - started,
  };
}

function wpsConnectorWppReadFormat() {
  const selection = wpsConnectorApp().Selection;
  if (!selection) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer selection is not available.");
  const font = selection.Font || {};
  const paragraph = selection.ParagraphFormat || {};
  return {
    host: "wpp",
    font: {
      name: String(wpsConnectorMember(font, "Name") || ""),
      size: Number(wpsConnectorMember(font, "Size") || 0) || undefined,
      bold: Boolean(wpsConnectorMember(font, "Bold")),
      italic: Boolean(wpsConnectorMember(font, "Italic")),
      color: wpsConnectorMember(font, "Color"),
    },
    paragraph: {
      alignment: wpsConnectorMember(paragraph, "Alignment"),
      spaceBefore: wpsConnectorMember(paragraph, "SpaceBefore"),
      spaceAfter: wpsConnectorMember(paragraph, "SpaceAfter"),
      lineSpacing: wpsConnectorMember(paragraph, "LineSpacing"),
    },
  };
}
function wpsConnectorWppFormatSelection(input = {}) {
  wpsConnectorApplyOperationScope(input);
  wpsConnectorSetSelectionFont({ name: input.fontName, size: input.fontSize, bold: input.bold, italic: input.italic });
  if (input.fontColor) {
    const font = wpsConnectorApp().Selection?.Font;
    if (font) font.Color = wpsConnectorColorValue(input.fontColor);
  }
  wpsConnectorSetParagraph({ alignment: wpsConnectorWppAlignment(input.alignment), spaceBefore: input.spaceBefore, spaceAfter: input.spaceAfter, lineSpacing: input.lineSpacing });
  return { host: "wpp", formatted: true };
}
function wpsConnectorWppAlignment(value) {
  const map = { left: 0, center: 1, right: 2, justify: 3 };
  if (value === undefined || value === null || value === "") return undefined;
  return map[String(value).toLowerCase()] ?? value;
}
function wpsConnectorWppVerticalAlignment(value) {
  const map = { top: 0, center: 1, middle: 1, bottom: 3 };
  if (value === undefined || value === null || value === "") return undefined;
  return map[String(value).toLowerCase()] ?? value;
}
function wpsConnectorWppTableCellText(table, row, column) {
  try {
    const cell = table.Cell(row, column);
    return String(wpsConnectorCall(cell?.Range?.Text) || "").replace(/\r?\x07/g, "").replace(/\r+$/g, "");
  } catch {
    return "";
  }
}
function wpsConnectorWppReadTable(input = {}) {
  const app = wpsConnectorApp();
  const tables = app.ActiveDocument?.Tables;
  if (!tables) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer tables collection is not available.");
  const tableIndex = input.tableIndex === undefined ? 1 : wpsConnectorInteger(input.tableIndex, "tableIndex", 1);
  const count = Number(wpsConnectorMember(tables, "Count") || 0);
  if (tableIndex > count) wpsConnectorFail("TABLE_NOT_FOUND", `Table not found: ${tableIndex}`, { tableIndex, tableCount: count });
  const table = tables.Item(tableIndex);
  const rowCount = Number(wpsConnectorMember(wpsConnectorMember(table, "Rows"), "Count") || 0);
  const columnCount = Number(wpsConnectorMember(wpsConnectorMember(table, "Columns"), "Count") || 0);
  const startRow = wpsConnectorInteger(input.startRow ?? 1, "startRow", 1);
  const startColumn = wpsConnectorInteger(input.startColumn ?? 1, "startColumn", 1);
  const endRow = Math.min(rowCount, input.maxRows === undefined ? rowCount : startRow + wpsConnectorInteger(input.maxRows, "maxRows", 1) - 1);
  const endColumn = Math.min(columnCount, input.maxColumns === undefined ? columnCount : startColumn + wpsConnectorInteger(input.maxColumns, "maxColumns", 1) - 1);
  const values = [];
  for (let r = startRow; r <= endRow; r += 1) {
    const row = [];
    for (let c = startColumn; c <= endColumn; c += 1) row.push(wpsConnectorWppTableCellText(table, r, c));
    values.push(row);
  }
  return { host: "wpp", tableIndex, tableCount: count, rowCount, columnCount, values,
    startRow, startColumn, endRow, endColumn, truncated: startRow > 1 || startColumn > 1 || endRow < rowCount || endColumn < columnCount };
}

function wpsConnectorWppListTables(input = {}) {
  const app = wpsConnectorApp();
  const tables = app.ActiveDocument?.Tables;
  if (!tables) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer tables collection is not available.");
  const count = Number(wpsConnectorMember(tables, "Count") || 0);
  const startTableIndex = wpsConnectorInteger(input.startTableIndex ?? 0, "startTableIndex", 0);
  const maxTables = Math.min(count, startTableIndex + (input.maxTables === undefined ? count : wpsConnectorInteger(input.maxTables, "maxTables", 1)));
  const includeValues = input.includeValues !== false;
  const maxRows = input.maxRows === undefined ? 500 : wpsConnectorInteger(input.maxRows, "maxRows", 1);
  const maxColumns = input.maxColumns === undefined ? 200 : wpsConnectorInteger(input.maxColumns, "maxColumns", 1);
  const items = [];
  for (let oneBased = startTableIndex + 1; oneBased <= maxTables; oneBased += 1) {
    let table = null;
    try { table = tables.Item(oneBased); } catch { continue; }
    const rowCount = Number(wpsConnectorMember(wpsConnectorMember(table, "Rows"), "Count") || 0);
    const columnCount = Number(wpsConnectorMember(wpsConnectorMember(table, "Columns"), "Count") || 0);
    const item = { host: "wpp", tableIndex: oneBased - 1, index: oneBased - 1, oneBasedTableIndex: oneBased, rowCount, columnCount, name: `表格 ${oneBased}`, truncated: false };
    if (includeValues) {
      const values = [];
      const rowsToRead = Math.min(rowCount, maxRows);
      const colsToRead = Math.min(columnCount, maxColumns);
      for (let r = 1; r <= rowsToRead; r += 1) {
        const row = [];
        for (let c = 1; c <= colsToRead; c += 1) row.push(wpsConnectorWppTableCellText(table, r, c));
        values.push(row);
      }
      item.values = values;
      item.truncated = rowsToRead < rowCount || colsToRead < columnCount;
    }
    items.push(item);
  }
  return { host: "wpp", count, tableCount: count, tables: items, truncated: startTableIndex > 0 || maxTables < count, nextStartTableIndex: maxTables < count ? maxTables : null };
}
function wpsConnectorWppOneBasedTableIndex(input = {}) {
  const raw = input.tableIndex === undefined ? 0 : Math.floor(Number(input.tableIndex));
  if (!Number.isFinite(raw) || raw < 0) wpsConnectorFail("INVALID_ARGUMENT", "tableIndex must be a 0-based non-negative number.", { tableIndex: input.tableIndex });
  return raw + 1;
}
function wpsConnectorWppSelectTable(input = {}) {
  const oneBasedTableIndex = wpsConnectorWppOneBasedTableIndex(input);
  const { table } = wpsConnectorWppTable({ ...input, tableIndex: oneBasedTableIndex });
  const range = table.Range;
  const tableIndex = oneBasedTableIndex - 1;
  if (!range || typeof range.Select !== "function") wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer table range selection is not available.", { tableIndex, oneBasedTableIndex });
  try { range.Select(); } catch (error) { wpsConnectorFail("WPP_SELECT_TABLE_FAILED", "WPS Writer failed to select the requested table.", { hostMessage: error.message, tableIndex, oneBasedTableIndex }); }
  return { host: "wpp", selected: true, tableIndex, oneBasedTableIndex, ...wpsConnectorWppTableSize(table) };
}

function wpsConnectorWppReplaceTableValues(input = {}) {
  const values = wpsConnectorRequireMatrix(input.values, "values");
  const oneBased = wpsConnectorWppOneBasedTableIndex(input);
  const { table } = wpsConnectorWppTable({ tableIndex: oneBased });
  const columnCount = Math.max(0, ...values.map((row) => row.length));
  if (!values.length || !columnCount) wpsConnectorFail("INVALID_ARGUMENT", "values must contain at least one row and one column.", { field: "values" });
  let size = wpsConnectorWppTableSize(table);
  const originalRowCount = size.rowCount;
  if (size.columnCount !== columnCount) {
    wpsConnectorFail("TABLE_COLUMN_MISMATCH", "目标 WPS 文字表格列数与源数据列数不一致。", { tableIndex: input.tableIndex, targetColumnCount: size.columnCount, sourceColumnCount: columnCount });
  }
  const allowStructuralChanges = input.allowStructuralChanges === true;
  if (size.rowCount !== values.length) {
    if (!allowStructuralChanges) wpsConnectorFail("TABLE_ROW_MISMATCH", "目标 WPS 文字表格行数与源数据行数不一致。", { tableIndex: input.tableIndex, targetRowCount: size.rowCount, sourceRowCount: values.length });
    if (size.rowCount < values.length) {
      wpsConnectorWppInsertTableRows({ tableIndex: oneBased, rowIndex: Math.max(1, size.rowCount), count: values.length - size.rowCount, position: "after" });
    } else {
      wpsConnectorWppDeleteTableRows({ tableIndex: oneBased, rowIndex: values.length + 1, count: size.rowCount - values.length });
    }
    size = wpsConnectorWppTableSize(table);
  }
  const write = wpsConnectorWppWriteTableValues(table, values, values.length, columnCount, input);
  return { host: "wpp", tableIndex: Number(input.tableIndex || 0), oneBasedTableIndex: oneBased, updated: true, rowCount: values.length, columnCount, writtenCells: write.writtenCells, structuralChangesApplied: originalRowCount !== values.length, ...write };
}
function wpsConnectorWppEnsureTableSyncAnchor(input = {}) {
  const oneBased = wpsConnectorWppOneBasedTableIndex(input);
  const read = wpsConnectorWppReadTable({ tableIndex: oneBased });
  const anchorTag = String(input.anchorTag || `wps-sync-table-${Number(input.tableIndex || 0)}`);
  return { host: "wpp", tableIndex: Number(input.tableIndex || 0), oneBasedTableIndex: oneBased, anchorTag, anchorTitle: anchorTag, rowCount: read.rowCount, columnCount: read.columnCount, fallback: true };
}
function wpsConnectorWppResolveTableSyncAnchor(input = {}) {
  const tableIndex = input.tableIndex === undefined ? 0 : Number(input.tableIndex);
  const tables = wpsConnectorWppListTables({ includeValues: input.includeValues !== false, maxTables: 200, maxRows: input.maxRows || 500, maxColumns: input.maxColumns || 200 }).tables;
  const found = tables.find((table) => Number(table.tableIndex) === tableIndex) || null;
  if (!found) wpsConnectorFail("TABLE_NOT_FOUND", `Table not found: ${tableIndex}`, { tableIndex, anchorTag: input.anchorTag || "" });
  return { ...found, anchorTag: input.anchorTag || `wps-sync-table-${tableIndex}`, fallback: true };
}
function wpsConnectorWppTable(input = {}) {
  const app = wpsConnectorApp();
  const tables = app.ActiveDocument?.Tables;
  if (!tables) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer tables collection is not available.");
  const tableIndex = input.tableIndex === undefined ? 1 : wpsConnectorInteger(input.tableIndex, "tableIndex", 1);
  const count = Number(wpsConnectorMember(tables, "Count") || 0);
  if (tableIndex > count) wpsConnectorFail("TABLE_NOT_FOUND", `Table not found: ${tableIndex}`, { tableIndex, tableCount: count });
  return { table: tables.Item(tableIndex), tableIndex, tableCount: count };
}
function wpsConnectorWppTableSize(table) {
  return {
    rowCount: Number(wpsConnectorMember(wpsConnectorMember(table, "Rows"), "Count") || 0),
    columnCount: Number(wpsConnectorMember(wpsConnectorMember(table, "Columns"), "Count") || 0),
  };
}
function wpsConnectorWppAssertCell(table, row, column) {
  const size = wpsConnectorWppTableSize(table);
  if (row < 1 || row > size.rowCount) wpsConnectorFail("INVALID_ARGUMENT", "row index is outside table bounds.", { row, rowCount: size.rowCount });
  if (column < 1 || column > size.columnCount) wpsConnectorFail("INVALID_ARGUMENT", "column index is outside table bounds.", { column, columnCount: size.columnCount });
  return size;
}

function wpsConnectorWppCellMergeInfo(table, tableIndex, row, column, suppliedMergedCells = null) {
  let cell = null;
  try { cell = table.Cell(row, column); } catch {}
  const mergedCells = Array.isArray(suppliedMergedCells) ? suppliedMergedCells : (() => { try { return wpsConnectorWppReadMergedCells({ tableIndex }).mergedCells || []; } catch { return []; } })();
  const region = mergedCells.find((item) => row >= item.startRow && row <= item.endRow && column >= item.startColumn && column <= item.endColumn) || null;
  return { merged: Boolean(region), mergeAnchor: region ? { row: region.startRow, column: region.startColumn } : { row, column }, mergeRegion: region, isMergeAnchor: !region || (region.startRow === row && region.startColumn === column), cellAvailable: Boolean(cell) };
}
function wpsConnectorWppCellRangeForText(cell) {
  const range = wpsConnectorSafeGet(cell, "Range");
  if (!range) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer cell range is not available.");
  let editRange = null;
  let rangeCreatedWithoutCellMarker = false;
  try { editRange = typeof range.Duplicate === "function" ? range.Duplicate() : range.Duplicate; } catch {}
  if (!editRange) {
    const app = wpsConnectorApp();
    const document = app.ActiveDocument;
    const start = Number(wpsConnectorSafeGet(range, "Start"));
    const end = Number(wpsConnectorSafeGet(range, "End"));
    if (document?.Range && Number.isFinite(start) && Number.isFinite(end)) {
      editRange = document.Range(start, Math.max(start, end - 1));
      rangeCreatedWithoutCellMarker = Boolean(editRange);
    }
  }
  if (!editRange) editRange = range;
  const start = Number(wpsConnectorSafeGet(editRange, "Start"));
  const end = Number(wpsConnectorSafeGet(editRange, "End"));
  if (!rangeCreatedWithoutCellMarker && Number.isFinite(start) && Number.isFinite(end) && end > start) {
    try { editRange.End = end - 1; } catch {}
  }
  return editRange;
}
function wpsConnectorWppReadTableCell(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const row = wpsConnectorInteger(input.row, "row", 1);
  const column = wpsConnectorInteger(input.col ?? input.column, "column", 1);
  wpsConnectorWppAssertCell(table, row, column);
  let cell = null;
  try { cell = table.Cell(row, column); } catch (error) { wpsConnectorFail("CELL_IN_MERGED_REGION", "Target cell is inside a merged region and is not directly addressable.", { tableIndex, row, column, hostMessage: error.message }); }
  const merge = wpsConnectorWppCellMergeInfo(table, tableIndex, row, column);
  return { host: "wpp", tableIndex, row, column, text: wpsConnectorWppTableCellText(table, row, column), merged: merge.merged, mergeAnchor: merge.mergeAnchor, mergeRegion: merge.mergeRegion, isMergeAnchor: merge.isMergeAnchor, format: wpsConnectorWppCellFormat(cell, row, column) };
}
function wpsConnectorWppWriteTableCell(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const row = wpsConnectorInteger(input.row, "row", 1);
  const column = wpsConnectorInteger(input.col ?? input.column, "column", 1);
  if (input.text === undefined || input.text === null) wpsConnectorFail("INVALID_ARGUMENT", "text is required.", { field: "text" });
  wpsConnectorWppAssertCell(table, row, column);
  let cell = null;
  try { cell = table.Cell(row, column); } catch (error) { wpsConnectorFail("CELL_IN_MERGED_REGION", "Target cell is inside a merged region and is not directly addressable.", { tableIndex, row, column, hostMessage: error.message }); }
  const merge = wpsConnectorWppCellMergeInfo(table, tableIndex, row, column);
  if (merge.merged && !merge.isMergeAnchor) wpsConnectorFail("CELL_IN_MERGED_REGION", "Only the anchor cell of a merged region can be written.", { tableIndex, row, column, mergeAnchor: merge.mergeAnchor, mergeRegion: merge.mergeRegion });
  const beforeText = wpsConnectorWppTableCellText(table, row, column);
  const text = String(input.text);
  try { wpsConnectorWppCellRangeForText(cell).Text = text; } catch (error) { wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer failed to write table cell text.", { tableIndex, row, column, hostMessage: error.message }); }
  const afterText = wpsConnectorWppTableCellText(table, row, column);
  return { host: "wpp", tableIndex, row, column, written: true, preserveStyle: input.preserveStyle !== false, beforeText, afterText, merged: merge.merged, mergeAnchor: merge.mergeAnchor, mergeRegion: merge.mergeRegion };
}

function wpsConnectorWppInsertTableRows(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const rowIndex = wpsConnectorInteger(input.rowIndex, "rowIndex", 1);
  const count = input.count === undefined ? 1 : wpsConnectorInteger(input.count, "count", 1);
  wpsConnectorWppAssertCell(table, rowIndex, 1);
  const after = String(input.position || "after").toLowerCase() !== "before";
  const rows = table.Rows;
  for (let i = 0; i < count; i += 1) {
    try {
      const ref = rows.Item(after ? rowIndex + i : rowIndex);
      if (after && typeof rows.Add === "function") rows.Add(ref);
      else if (typeof rows.Add === "function") rows.Add(ref);
      else wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer row insertion is not available.");
    } catch (error) {
      if (error?.code) throw error;
      wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer failed to insert table rows.", { hostMessage: error.message });
    }
  }
  return { host: "wpp", insertedRows: count, tableIndex, rowIndex, position: after ? "after" : "before", ...wpsConnectorWppTableSize(table) };
}
function wpsConnectorWppDeleteTableRows(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const rowIndex = wpsConnectorInteger(input.rowIndex, "rowIndex", 1);
  const count = input.count === undefined ? 1 : wpsConnectorInteger(input.count, "count", 1);
  const size = wpsConnectorWppAssertCell(table, rowIndex, 1);
  if (rowIndex + count - 1 > size.rowCount) wpsConnectorFail("INVALID_ARGUMENT", "row delete range exceeds table bounds.", { rowIndex, count, rowCount: size.rowCount });
  for (let i = 0; i < count; i += 1) {
    try { table.Rows.Item(rowIndex).Delete(); } catch (error) { wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer failed to delete table rows.", { hostMessage: error.message }); }
  }
  return { host: "wpp", deletedRows: count, tableIndex, rowIndex, ...wpsConnectorWppTableSize(table) };
}
function wpsConnectorWppInsertTableColumns(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const columnIndex = wpsConnectorInteger(input.columnIndex, "columnIndex", 1);
  const count = input.count === undefined ? 1 : wpsConnectorInteger(input.count, "count", 1);
  wpsConnectorWppAssertCell(table, 1, columnIndex);
  const after = String(input.position || "after").toLowerCase() !== "before";
  const columns = table.Columns;
  for (let i = 0; i < count; i += 1) {
    try {
      const ref = columns.Item(after ? columnIndex + i : columnIndex);
      if (typeof columns.Add === "function") columns.Add(ref);
      else wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer column insertion is not available.");
    } catch (error) {
      if (error?.code) throw error;
      wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer failed to insert table columns.", { hostMessage: error.message });
    }
  }
  return { host: "wpp", insertedColumns: count, tableIndex, columnIndex, position: after ? "after" : "before", ...wpsConnectorWppTableSize(table) };
}
function wpsConnectorWppDeleteTableColumns(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const columnIndex = wpsConnectorInteger(input.columnIndex, "columnIndex", 1);
  const count = input.count === undefined ? 1 : wpsConnectorInteger(input.count, "count", 1);
  const size = wpsConnectorWppAssertCell(table, 1, columnIndex);
  if (columnIndex + count - 1 > size.columnCount) wpsConnectorFail("INVALID_ARGUMENT", "column delete range exceeds table bounds.", { columnIndex, count, columnCount: size.columnCount });
  for (let i = 0; i < count; i += 1) {
    try { table.Columns.Item(columnIndex).Delete(); } catch (error) { wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer failed to delete table columns.", { hostMessage: error.message }); }
  }
  return { host: "wpp", deletedColumns: count, tableIndex, columnIndex, ...wpsConnectorWppTableSize(table) };
}
function wpsConnectorWppMergeTableVerified(input={},merge){
  const core=globalThis.ConnectorIncremental,plan=core.verifiedTableHorizontalMergePlan(input,"wpp"),rev=wpsConnectorWppRevisionState();
  if(rev.trackChangesState||rev.revisionCount!==0)wpsConnectorFail("PLAN_TABLE_MERGE_UNVERIFIABLE","No tracked revisions permitted.");
  const inspect=()=>{
    const snapshot=wpsConnectorWppStrictDocumentSnapshot(),doc=snapshot.model.document,table=doc.Tables.Item(plan.index),[a,b]=snapshot.bounds[plan.index-1]||[],start=snapshot.model.contentStart,end=Number(wpsConnectorMember(snapshot.model.content,"End"));
    if(!table||!Number.isInteger(a)||!Number.isInteger(b)||a<start||b<=a||b>end)wpsConnectorFail("PLAN_TABLE_MERGE_UNVERIFIABLE","Native exact table bounds unavailable.");
    const xml=core.verifiedTableHorizontalMergeXml(wpsConnectorWppTableOoxml(table)?.xml,plan);
    const nativeText=(s,e)=>{const r=doc.Range(s,e),v=wpsConnectorMember(r,"Text");return Number(wpsConnectorMember(r,"Start"))===s&&Number(wpsConnectorMember(r,"End"))===e&&typeof v==="string"?v:null;};
    let prefix=null,suffix=null;try{prefix=nativeText(start,a);suffix=nativeText(b,end);}catch{}
    if(prefix===null||suffix===null){if(end-start!==snapshot.raw.length)wpsConnectorFail("PLAN_TABLE_MERGE_UNVERIFIABLE","Body outside target native ranges unavailable.");prefix=snapshot.raw.slice(0,a-start);suffix=snapshot.raw.slice(b-start);}
    const anchor=table.Cell(plan.row+1,plan.start+1),text=wpsConnectorMember(anchor?.Range,"Text");
    if(typeof text!=="string"||text.replace(/\r?\x07$/,"").replace(/\r+$/,"")!==plan.expectedValues[plan.row][plan.start])wpsConnectorFail("PLAN_TABLE_TARGET_CHANGED","Native anchor text differs.");
    if(!xml.merged&&JSON.stringify(wpsConnectorWppStrictTableValues(table).values)!==JSON.stringify(plan.expectedValues))wpsConnectorFail("PLAN_TABLE_TARGET_CHANGED","Native complete rectangular matrix differs.");
    return {snapshot,table,anchor,xml,prefix,suffix,a,b};
  };
  const before=inspect();if(before.xml.merged===merge)return {host:"wpp",tableIndex:plan.index,merged:merge,changed:false,blocksOk:true,verification:{ok:true,status:"passed",nativeAndXmlGeometry:true,contentsPreserved:true,otherCellsAndBodyPreserved:true}};
  const end=merge?before.table.Cell(plan.row+1,plan.end+1):null;
  if(typeof before.anchor?.[merge?"Merge":"Split"]!=="function"||merge&&!end)wpsConnectorFail("PLAN_TABLE_MERGE_UNVERIFIABLE","Native exact merge/split unavailable; no write.");
  try{
    if(merge)before.anchor.Merge(end);else before.anchor.Split(1,plan.span);
    const after=inspect(),delta=after.b-before.b;
    const boundsOk=before.a===after.a&&before.snapshot.bounds.length===after.snapshot.bounds.length&&before.snapshot.bounds.every(([s,e],i)=>i===plan.index-1||JSON.stringify(after.snapshot.bounds[i])===JSON.stringify(i<plan.index-1?[s,e]:[s+delta,e+delta]));
    const other=before.prefix===after.prefix&&before.suffix===after.suffix&&boundsOk&&JSON.stringify(before.xml.untouched)===JSON.stringify(after.xml.untouched)&&JSON.stringify(before.xml.layout)===JSON.stringify(after.xml.layout)&&before.xml.tableEnvelope===after.xml.tableEnvelope;
    if(after.xml.merged!==merge||!other)throw Error("Native geometry, original body, other cells or table layout did not verify.");
    return {host:"wpp",tableIndex:plan.index,merged:merge,changed:true,blocksOk:true,verification:{ok:true,status:"passed",nativeAndXmlGeometry:true,contentsPreserved:true,otherCellsAndBodyPreserved:true}};
  }catch(e){return {host:"wpp",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"TABLE_MERGE_UNVERIFIED",message:e.message,possiblyApplied:true,replay:false}};}
}
function wpsConnectorWppMergeTableCells(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const startRow = wpsConnectorInteger(input.startRow, "startRow", 1);
  const startColumn = wpsConnectorInteger(input.startColumn, "startColumn", 1);
  const endRow = wpsConnectorInteger(input.endRow, "endRow", 1);
  const endColumn = wpsConnectorInteger(input.endColumn, "endColumn", 1);
  if (endRow < startRow || endColumn < startColumn) wpsConnectorFail("INVALID_ARGUMENT", "merge end cell must be after start cell.", { startRow, startColumn, endRow, endColumn });
  wpsConnectorWppAssertCell(table, startRow, startColumn);
  wpsConnectorWppAssertCell(table, endRow, endColumn);
  const target = { startRow, startColumn, endRow, endColumn, rowSpan: endRow - startRow + 1, columnSpan: endColumn - startColumn + 1 };
  const beforeState = wpsConnectorWppReadMergedState(table, tableIndex);
  const overlapping = beforeState.mergedCells.filter((region) => wpsConnectorWppRectsOverlap(region, target));
  const exact = overlapping.length === 1 && wpsConnectorWppRectsEqual(overlapping[0], target);
  if (overlapping.length && !exact) {
    wpsConnectorFail("MERGE_OVERLAP", "Requested range partially overlaps an existing merged region; no merge was attempted.", { tableIndex, target, overlapping });
  }
  if (exact) {
    return {
      host: "wpp", merged: true, alreadyMerged: true, changed: false, verified: beforeState.verified,
      tableIndex, indexBase: 1, ...target,
      mergedCells: beforeState.mergedCells, count: beforeState.mergedCells.length, complete: beforeState.complete,
      readMethod: beforeState.readMethod, warnings: beforeState.warnings,
    };
  }
  const beforeTexts = [];
  for (let row = startRow; row <= endRow; row += 1) {
    for (let column = startColumn; column <= endColumn; column += 1) {
      let cell = null;
      try { cell = table.Cell(row, column); } catch (error) {
        wpsConnectorFail("CELL_IN_MERGED_REGION", "Target cell is not directly addressable; check existing merged regions.", { tableIndex, row, column, hostMessage: error?.message || String(error) });
      }
      beforeTexts.push({ row, column, text: wpsConnectorWppTableCellText(table, row, column) });
    }
  }
  try {
    table.Cell(startRow, startColumn).Merge(table.Cell(endRow, endColumn));
  } catch (error) {
    wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer failed to merge table cells.", { hostMessage: error?.message || String(error), tableIndex, ...target });
  }
  const afterState = wpsConnectorWppReadMergedState(table, tableIndex);
  const observed = afterState.mergedCells.find((region) => wpsConnectorWppRectsEqual(region, target)) || null;
  const anchorText = wpsConnectorWppTableCellText(table, startRow, startColumn);
  const missingTexts = beforeTexts.filter((item) => item.text.trim() !== "" && !anchorText.includes(item.text));
  const contentPreserved = missingTexts.length === 0;
  const warnings = [...(afterState.warnings || [])];
  if (!contentPreserved) warnings.push(`合并后回读未在合并单元格文本中找到 ${missingTexts.length} 个原有非空单元格文本，可能丢失或被宿主重排。`);
  if (!afterState.verified) warnings.push("WordOpenXML 不可用，未能完成权威回读确认。");
  const verified = afterState.verified && Boolean(observed) && contentPreserved;
  if (!verified && afterState.verified) warnings.push("合并后的原生回读未确认目标区域。");
  return {
    host: "wpp", merged: Boolean(observed), changed: true, verified,
    tableIndex, indexBase: 1, ...target,
    anchorText, beforeTexts, missingTexts, contentPreserved,
    mergedCells: afterState.mergedCells, count: afterState.mergedCells.length, complete: afterState.complete,
    readMethod: afterState.readMethod, warnings,
  };
}
function wpsConnectorWppFormatTable(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const applied = [];
  if (input.border !== undefined) { try { table.Borders.Enable = input.border ? 1 : 0; applied.push("border"); } catch {} }
  const align = wpsConnectorWppAlignment(input.alignment);
  if (align !== undefined) { try { table.Range.ParagraphFormat.Alignment = align; applied.push("alignment"); } catch {} }
  if (input.headerRowBold !== undefined) { try { table.Rows.Item(1).Range.Font.Bold = input.headerRowBold ? -1 : 0; applied.push("headerRowBold"); } catch {} }
  if (input.fontName) { try { table.Range.Font.Name = String(input.fontName); applied.push("fontName"); } catch {} }
  if (input.fontSize) { try { table.Range.Font.Size = Number(input.fontSize); applied.push("fontSize"); } catch {} }
  if (input.cellPadding) applied.push(...wpsConnectorWppApplyTablePadding(table, input.cellPadding));
  if (input.textDirection || input.horizontalText) applied.push(...wpsConnectorWppSetTableTextDirection(table, "horizontal"));
  if (input.rowHeightRule) applied.push(...wpsConnectorWppSetTableRowHeightRule(table, input.rowHeightRule));
  if (input.fitToWindow || input.fitToPageWidth || input.preferredWidthPercent) applied.push(...wpsConnectorWppFitTableToPage(table, input.preferredWidthPercent || 100));
  if (input.autofit) { try { table.AutoFitBehavior?.(1); applied.push("autofit"); } catch {} }
  return { host: "wpp", formattedTable: true, tableIndex, applied, ...wpsConnectorWppTableSize(table) };
}
function wpsConnectorSafeGet(object, name) { try { return object ? wpsConnectorMember(object, name) : null; } catch { return null; } }
function wpsConnectorSafeSet(object, name, value) { if (!object || value === undefined || value === null) return false; try { object[name] = /Color$/i.test(name) ? wpsConnectorColorValue(value) : value; return true; } catch { return false; } }
function wpsConnectorWppRecordSet(diagnostics, field, ok) {
  if (!diagnostics || !field) return ok;
  diagnostics.attempted?.add(field);
  if (!ok) diagnostics.unsupported?.add(field);
  return ok;
}
function wpsConnectorWppTrySet(diagnostics, prefix, object, property, value, field) {
  if (value === undefined || value === null) return false;
  const path = prefix ? `${prefix}.${field}` : field;
  return wpsConnectorWppRecordSet(diagnostics, path, wpsConnectorSafeSet(object, property, value));
}
function wpsConnectorBoolFormat(value) { return value === -1 || value === 1 || value === true; }
function wpsConnectorWppColorText(value) {
  if (typeof value === "number" && Number.isFinite(value)) {
    const rgb = (value >>> 0) & 0xFFFFFF;
    return `#${[rgb & 0xFF, (rgb >>> 8) & 0xFF, (rgb >>> 16) & 0xFF].map((part) => part.toString(16).padStart(2, "0")).join("").toUpperCase()}`;
  }
  const text = String(value ?? "").trim();
  if (/^0x[0-9a-f]{6,8}$/i.test(text)) return wpsConnectorWppColorText(Number.parseInt(text, 16));
  if (/^[0-9a-f]{6}$/i.test(text)) return `#${text.toUpperCase()}`;
  return value;
}
function wpsConnectorWppAlignmentComparable(value) {
  const numeric = Number(value);
  if (numeric === -4131) return 0;
  if (numeric === -4108) return 1;
  if (numeric === -4152) return 2;
  const text = String(value ?? "").trim().toLowerCase();
  if (text === "left") return 0;
  if (text === "center" || text === "middle") return 1;
  if (text === "right") return 2;
  return Number.isFinite(numeric) && String(value ?? "").trim() !== "" ? numeric : text;
}
function wpsConnectorWppVerticalAlignmentComparable(value) {
  const numeric = Number(value);
  if (numeric === 0) return "top";
  if (numeric === 1) return "center";
  if (numeric === 3) return "bottom";
  const text = String(value ?? "").trim().toLowerCase();
  if (text === "middle") return "center";
  return text;
}
function wpsConnectorWppBorderLineStyle(value) {
  if (value === undefined || value === null || value === "") return value;
  const map = { none: 0, nil: 0, single: 1, solid: 1 };
  const text = String(value).trim().toLowerCase();
  return map[text] ?? value;
}
function wpsConnectorWppBorderLineStyleComparable(value) {
  const numeric = Number(value);
  if (numeric === 0) return "nil";
  if (numeric === 1) return "single";
  const text = String(value ?? "").trim().toLowerCase();
  if (text === "none") return "nil";
  if (text === "solid") return "single";
  return text;
}
function wpsConnectorWppBorderLineWidth(value) {
  const numeric = Number(value);
  if (!Number.isFinite(numeric)) return value;
  const pointsToHost = new Map([[0.25, 2], [0.5, 4], [0.75, 6], [1, 8], [1.5, 12], [2.25, 18], [3, 24], [4.5, 36], [6, 48]]);
  for (const [points, hostValue] of pointsToHost) if (Math.abs(numeric - points) < 0.001) return hostValue;
  return numeric;
}
function wpsConnectorWppBorderLineWidthComparable(value) {
  const numeric = Number(value);
  if (!Number.isFinite(numeric)) return value;
  const hostToPoints = new Map([[2, 0.25], [4, 0.5], [6, 0.75], [8, 1], [12, 1.5], [18, 2.25], [24, 3], [36, 4.5], [48, 6]]);
  return hostToPoints.get(numeric) ?? numeric;
}
function wpsConnectorWppFontName(font) {
  return wpsConnectorSafeGet(font, "NameFarEast") || wpsConnectorSafeGet(font, "Name") || wpsConnectorSafeGet(font, "NameAscii");
}
function wpsConnectorBorderFormat(borders) {
  const out = { enable: wpsConnectorBoolFormat(wpsConnectorSafeGet(borders, "Enable")), items: [], edges: {} };
  const edgeIndexes = [["top", -1], ["left", -2], ["bottom", -3], ["right", -4], ["insideH", -5], ["insideV", -6]];
  for (const [edge, index] of edgeIndexes) {
    let border = null;
    try { border = typeof borders?.Item === "function" ? borders.Item(index) : null; } catch {}
    if (!border) { try { border = typeof borders?.Item === "function" ? borders.Item(Math.abs(index)) : null; } catch {} }
    if (!border) continue;
    const lineStyle = wpsConnectorSafeGet(border, "LineStyle");
    const lineWidth = wpsConnectorSafeGet(border, "LineWidth") ?? wpsConnectorSafeGet(border, "Weight");
    const item = { edge, index, lineStyle, lineWidth, type: wpsConnectorWppBorderLineStyleComparable(lineStyle), width: wpsConnectorWppBorderLineWidthComparable(lineWidth), color: wpsConnectorWppColorText(wpsConnectorSafeGet(border, "Color")) };
    out.items.push(item);
    out.edges[edge] = { lineStyle: item.lineStyle, lineWidth: item.lineWidth, type: item.type, width: item.width, color: item.color };
  }
  if (!out.items.length) {
    const aggregate = { lineStyle: wpsConnectorSafeGet(borders, "LineStyle"), lineWidth: wpsConnectorSafeGet(borders, "LineWidth") ?? wpsConnectorSafeGet(borders, "Weight"), color: wpsConnectorWppColorText(wpsConnectorSafeGet(borders, "Color")) };
    if (Object.values(aggregate).some((value) => value !== undefined && value !== null && value !== "")) out.aggregate = aggregate;
  }
  return out;
}
function wpsConnectorApplyBorderFormat(borders, format = {}, diagnostics = null, prefix = "borders") {
  const applied = [];
  if (!format) return applied;
  if (!borders) {
    if (format.enable !== undefined && format.enable !== null) wpsConnectorWppRecordSet(diagnostics, `${prefix}.enable`, false);
    for (const item of format.items || []) for (const [field, value] of [["lineStyle", item.lineStyle], ["lineWidth", item.lineWidth ?? item.width], ["color", item.color]]) if (value !== undefined && value !== null) wpsConnectorWppRecordSet(diagnostics, `${prefix}.items.${field}`, false);
    for (const [edge, item] of Object.entries(format.edges || {})) for (const [field, value] of [["lineStyle", item?.lineStyle ?? item?.type], ["lineWidth", item?.lineWidth ?? item?.width], ["color", item?.color]]) if (value !== undefined && value !== null) wpsConnectorWppRecordSet(diagnostics, `${prefix}.${edge}.${field}`, false);
    return applied;
  }
  if (format.enable !== undefined && wpsConnectorWppTrySet(diagnostics, prefix, borders, "Enable", format.enable, "enable")) applied.push("borders.enable");
  for (const item of format.items || []) {
    let border = null;
    const edgeIndex = { top: -1, left: -2, bottom: -3, right: -4, insideH: -5, insideV: -6, horizontal: -5, vertical: -6 }[item.edge];
    try { border = typeof borders.Item === "function" ? borders.Item(item.index ?? edgeIndex) : null; } catch {}
    if (!border && edgeIndex !== undefined) { try { border = typeof borders.Item === "function" ? borders.Item(edgeIndex) : null; } catch {} }
    if (!border && edgeIndex !== undefined) { try { border = typeof borders.Item === "function" ? borders.Item(Math.abs(edgeIndex)) : null; } catch {} }
    const itemPrefix = item.edge ? `${prefix}.${item.edge}` : `${prefix}.items`;
    if (!border) {
      for (const [field, value] of [["lineStyle", item.lineStyle], ["lineWidth", item.lineWidth ?? item.width], ["weight", !item.lineWidth ? item.weight : undefined], ["color", item.color]]) {
        if (value !== undefined && value !== null) wpsConnectorWppRecordSet(diagnostics, `${itemPrefix}.${field}`, false);
      }
      continue;
    }
    const lineStyle = item.lineStyle ?? item.type;
    const lineWidth = item.lineWidth ?? item.width;
    if (lineStyle !== undefined && wpsConnectorWppTrySet(diagnostics, itemPrefix, border, "LineStyle", wpsConnectorWppBorderLineStyle(lineStyle), "lineStyle")) applied.push(`border:${item.index}:lineStyle`);
    if (lineWidth !== undefined && wpsConnectorWppTrySet(diagnostics, itemPrefix, border, "LineWidth", wpsConnectorWppBorderLineWidth(lineWidth), "lineWidth")) applied.push(`border:${item.index}:lineWidth`);
    if (lineWidth === undefined && item.weight !== undefined && wpsConnectorWppTrySet(diagnostics, itemPrefix, border, "Weight", item.weight, "weight")) applied.push(`border:${item.index}:weight`);
    if (item.color !== undefined && wpsConnectorWppTrySet(diagnostics, itemPrefix, border, "Color", item.color, "color")) applied.push(`border:${item.index}:color`);
  }
  for (const [edge, item] of Object.entries(format.edges || {})) {
    const index = { top: -1, left: -2, bottom: -3, right: -4, insideH: -5, insideV: -6, horizontal: -5, vertical: -6 }[edge];
    if (index === undefined || (format.items || []).some((candidate) => candidate.edge === edge)) continue;
    let border = null;
    try { border = typeof borders.Item === "function" ? borders.Item(index) : null; } catch {}
    if (!border) { try { border = typeof borders.Item === "function" ? borders.Item(Math.abs(index)) : null; } catch {} }
    const edgePrefix = `${prefix}.${edge}`;
    if (!border) {
      for (const [field, value] of [["lineStyle", item.lineStyle ?? item.type], ["lineWidth", item.lineWidth ?? item.width], ["color", item.color]]) {
        if (value !== undefined && value !== null) wpsConnectorWppRecordSet(diagnostics, `${edgePrefix}.${field}`, false);
      }
      continue;
    }
    const lineStyle = item.lineStyle ?? item.type;
    const lineWidth = item.lineWidth ?? item.width;
    if (lineStyle !== undefined && wpsConnectorWppTrySet(diagnostics, edgePrefix, border, "LineStyle", wpsConnectorWppBorderLineStyle(lineStyle), "lineStyle")) applied.push(`border:${edge}:lineStyle`);
    if (lineWidth !== undefined && wpsConnectorWppTrySet(diagnostics, edgePrefix, border, "LineWidth", wpsConnectorWppBorderLineWidth(lineWidth), "lineWidth")) applied.push(`border:${edge}:lineWidth`);
    if (item.color !== undefined && wpsConnectorWppTrySet(diagnostics, edgePrefix, border, "Color", item.color, "color")) applied.push(`border:${edge}:color`);
  }
  return applied;
}
function wpsConnectorWppRangeFormat(range) {
  const font = wpsConnectorSafeGet(range, "Font");
  const paragraph = wpsConnectorSafeGet(range, "ParagraphFormat");
  const shading = wpsConnectorSafeGet(range, "Shading");
  return {
    font: { name: wpsConnectorWppFontName(font), nameFarEast: wpsConnectorSafeGet(font, "NameFarEast"), nameAscii: wpsConnectorSafeGet(font, "NameAscii"), size: wpsConnectorSafeGet(font, "Size"), bold: wpsConnectorBoolFormat(wpsConnectorSafeGet(font, "Bold")), italic: wpsConnectorBoolFormat(wpsConnectorSafeGet(font, "Italic")), underline: wpsConnectorUnderlineFormat(wpsConnectorSafeGet(font, "Underline")), color: wpsConnectorWppColorText(wpsConnectorSafeGet(font, "Color")), highlightColor: wpsConnectorWppColorText(wpsConnectorSafeGet(font, "HighlightColor")) },
    paragraph: { alignment: wpsConnectorSafeGet(paragraph, "Alignment"), spaceBefore: wpsConnectorSafeGet(paragraph, "SpaceBefore"), spaceAfter: wpsConnectorSafeGet(paragraph, "SpaceAfter"), lineSpacing: wpsConnectorSafeGet(paragraph, "LineSpacing"), lineSpacingRule: wpsConnectorSafeGet(paragraph, "LineSpacingRule"), leftIndent: wpsConnectorSafeGet(paragraph, "LeftIndent"), firstLineIndent: wpsConnectorSafeGet(paragraph, "FirstLineIndent"), rightIndent: wpsConnectorSafeGet(paragraph, "RightIndent"), wordWrap: wpsConnectorBoolFormat(wpsConnectorSafeGet(paragraph, "WordWrap")), keepWithNext: wpsConnectorBoolFormat(wpsConnectorSafeGet(paragraph, "KeepWithNext")), keepTogether: wpsConnectorBoolFormat(wpsConnectorSafeGet(paragraph, "KeepTogether")), pageBreakBefore: wpsConnectorBoolFormat(wpsConnectorSafeGet(paragraph, "PageBreakBefore")) },
    shading: { backgroundColor: wpsConnectorWppColorText(wpsConnectorSafeGet(shading, "BackgroundPatternColor")), foregroundColor: wpsConnectorWppColorText(wpsConnectorSafeGet(shading, "ForegroundPatternColor")), texture: wpsConnectorSafeGet(shading, "Texture") },
  };
}
function wpsConnectorApplyWppRangeCellFormat(range, format = {}, diagnostics = null) {
  const applied = wpsConnectorApplyWppRangeFormat(range, format, diagnostics, "cells");
  applied.push(...wpsConnectorApplyBorderFormat(wpsConnectorSafeGet(range, "Borders"), format.borders, diagnostics, "cells.borders"));
  const cells = wpsConnectorSafeGet(range, "Cells");
  if (format.verticalAlignment !== undefined && format.verticalAlignment !== null) {
    const verticalAlignment = wpsConnectorWppVerticalAlignment(format.verticalAlignment);
    const ok = wpsConnectorWppRecordSet(diagnostics, "cells.verticalAlignment", wpsConnectorSafeSet(cells, "VerticalAlignment", verticalAlignment) || wpsConnectorSafeSet(range, "VerticalAlignment", verticalAlignment));
    if (ok) applied.push("cells.verticalAlignment");
  }
  const padding = format.padding || {};
  for (const [key, prop] of [["top", "TopPadding"], ["bottom", "BottomPadding"], ["left", "LeftPadding"], ["right", "RightPadding"]]) {
    if (padding[key] !== undefined && padding[key] !== null) {
      const ok = wpsConnectorWppRecordSet(diagnostics, `cells.padding.${key}`, wpsConnectorSafeSet(cells, prop, padding[key]) || wpsConnectorSafeSet(range, prop, padding[key]));
      if (ok) applied.push(`cells.padding.${key}`);
    }
  }
  return applied;
}
function wpsConnectorApplyWppRangeFormat(range, format = {}, diagnostics = null, diagnosticPrefix = "") {
  const applied = [];
  const font = wpsConnectorSafeGet(range, "Font");
  const paragraph = wpsConnectorSafeGet(range, "ParagraphFormat");
  const shading = wpsConnectorSafeGet(range, "Shading");
  const f = format.font || {};
  if (f.name !== undefined && f.name !== null) {
    const nameApplied = wpsConnectorSafeSet(font, "Name", f.name);
    const farEastNameApplied = wpsConnectorSafeSet(font, "NameFarEast", f.name);
    const asciiNameApplied = wpsConnectorSafeSet(font, "NameAscii", f.name);
    const otherNameApplied = wpsConnectorSafeSet(font, "NameOther", f.name);
    wpsConnectorWppRecordSet(diagnostics, diagnosticPrefix ? `${diagnosticPrefix}.font.name` : "font.name", nameApplied || farEastNameApplied || asciiNameApplied || otherNameApplied);
    if (nameApplied || farEastNameApplied || asciiNameApplied || otherNameApplied) applied.push("font.name");
  }
  if (f.nameFarEast !== undefined && f.nameFarEast !== null && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, font, "NameFarEast", f.nameFarEast, "font.nameFarEast")) applied.push("font.nameFarEast");
  if (f.nameAscii !== undefined && f.nameAscii !== null && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, font, "NameAscii", f.nameAscii, "font.nameAscii")) applied.push("font.nameAscii");
  if (f.size !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, font, "Size", f.size, "font.size")) applied.push("font.size");
  if (typeof f.bold === "boolean" && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, font, "Bold", f.bold ? -1 : 0, "font.bold")) applied.push("font.bold");
  if (typeof f.italic === "boolean" && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, font, "Italic", f.italic ? -1 : 0, "font.italic")) applied.push("font.italic");
  if (f.color !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, font, "Color", f.color, "font.color")) applied.push("font.color");
  if (f.underline !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, font, "Underline", f.underline === true ? 1 : f.underline === false ? 0 : f.underline, "font.underline")) applied.push("font.underline");
  if (f.highlightColor !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, font, "HighlightColor", f.highlightColor, "font.highlightColor")) applied.push("font.highlightColor");
  const p = format.paragraph || {};
  const paragraphAlignment = p.alignment ?? format.horizontalAlignment;
  if (paragraphAlignment !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, paragraph, "Alignment", wpsConnectorWppAlignment(paragraphAlignment), "paragraph.alignment")) applied.push("paragraph.alignment");
  if (p.spaceBefore !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, paragraph, "SpaceBefore", p.spaceBefore, "paragraph.spaceBefore")) applied.push("paragraph.spaceBefore");
  if (p.spaceAfter !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, paragraph, "SpaceAfter", p.spaceAfter, "paragraph.spaceAfter")) applied.push("paragraph.spaceAfter");
  const lineSpacingValue = p.lineSpacing !== undefined ? p.lineSpacing : p.lineSpacingValue;
  if (lineSpacingValue !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, paragraph, "LineSpacing", lineSpacingValue, "paragraph.lineSpacing")) applied.push("paragraph.lineSpacing");
  if (p.lineSpacingRule !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, paragraph, "LineSpacingRule", p.lineSpacingRule, "paragraph.lineSpacingRule")) applied.push("paragraph.lineSpacingRule");
  if (p.leftIndent !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, paragraph, "LeftIndent", p.leftIndent, "paragraph.leftIndent")) applied.push("paragraph.leftIndent");
  if (p.firstLineIndent !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, paragraph, "FirstLineIndent", p.firstLineIndent, "paragraph.firstLineIndent")) applied.push("paragraph.firstLineIndent");
  if (p.rightIndent !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, paragraph, "RightIndent", p.rightIndent, "paragraph.rightIndent")) applied.push("paragraph.rightIndent");
  if (typeof p.wordWrap === "boolean" && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, paragraph, "WordWrap", p.wordWrap ? -1 : 0, "paragraph.wordWrap")) applied.push("paragraph.wordWrap");
  if (typeof p.keepWithNext === "boolean" && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, paragraph, "KeepWithNext", p.keepWithNext ? -1 : 0, "paragraph.keepWithNext")) applied.push("paragraph.keepWithNext");
  if (typeof p.keepTogether === "boolean" && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, paragraph, "KeepTogether", p.keepTogether ? -1 : 0, "paragraph.keepTogether")) applied.push("paragraph.keepTogether");
  if (typeof p.pageBreakBefore === "boolean" && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, paragraph, "PageBreakBefore", p.pageBreakBefore ? -1 : 0, "paragraph.pageBreakBefore")) applied.push("paragraph.pageBreakBefore");
  const s = format.shading || {};
  if (s.backgroundColor !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, shading, "BackgroundPatternColor", s.backgroundColor, "shading.backgroundColor")) applied.push("shading.backgroundColor");
  if (s.foregroundColor !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, shading, "ForegroundPatternColor", s.foregroundColor, "shading.foregroundColor")) applied.push("shading.foregroundColor");
  const texture = s.texture ?? s.pattern;
  if (texture !== undefined && wpsConnectorWppTrySet(diagnostics, diagnosticPrefix, shading, "Texture", texture, "shading.texture")) applied.push("shading.texture");
  return applied;
}
function wpsConnectorWppCellFormat(cell, row, column) {
  const range = wpsConnectorSafeGet(cell, "Range");
  return { row, column, width: wpsConnectorSafeGet(cell, "Width"), height: wpsConnectorSafeGet(cell, "Height"), verticalAlignment: wpsConnectorSafeGet(cell, "VerticalAlignment"), padding: { top: wpsConnectorSafeGet(cell, "TopPadding"), bottom: wpsConnectorSafeGet(cell, "BottomPadding"), left: wpsConnectorSafeGet(cell, "LeftPadding"), right: wpsConnectorSafeGet(cell, "RightPadding") }, borders: wpsConnectorBorderFormat(wpsConnectorSafeGet(cell, "Borders")), ...wpsConnectorWppRangeFormat(range) };
}
function wpsConnectorApplyWppCellFormat(cell, format = {}, diagnostics = null) {
  const applied = [];
  const rangeFormat = format.wrapText === undefined || format.paragraph?.wordWrap !== undefined
    ? format
    : { ...format, paragraph: { ...(format.paragraph || {}), wordWrap: format.wrapText } };
  applied.push(...wpsConnectorApplyWppRangeFormat(wpsConnectorSafeGet(cell, "Range"), rangeFormat, diagnostics, "cells"));
  applied.push(...wpsConnectorApplyBorderFormat(wpsConnectorSafeGet(cell, "Borders"), format.borders, diagnostics, "cells.borders"));
  if (format.verticalAlignment !== undefined && wpsConnectorWppTrySet(diagnostics, "cells", cell, "VerticalAlignment", wpsConnectorWppVerticalAlignment(format.verticalAlignment), "verticalAlignment")) applied.push("cell.verticalAlignment");
  const p = format.padding || {};
  for (const [key, prop] of [["top", "TopPadding"], ["bottom", "BottomPadding"], ["left", "LeftPadding"], ["right", "RightPadding"]]) {
    if (p[key] !== undefined && wpsConnectorWppTrySet(diagnostics, "cells.padding", cell, prop, p[key], key)) applied.push(`cell.padding.${key}`);
  }
  if (format.width !== undefined && wpsConnectorWppTrySet(diagnostics, "cells", cell, "Width", format.width, "width")) applied.push("cell.width");
  if (format.height !== undefined && wpsConnectorWppTrySet(diagnostics, "cells", cell, "Height", format.height, "height")) applied.push("cell.height");
  for (const [key, value] of [["numberFormat", format.numberFormat], ["numberFormatLocal", format.numberFormatLocal]]) {
    if (value !== undefined && value !== null) wpsConnectorWppRecordSet(diagnostics, `cells.${key}`, false);
  }
  return applied;
}
function wpsConnectorWppApplyTablePadding(table, padding = {}) {
  const applied = [];
  for (const [key, prop] of [["top", "TopPadding"], ["bottom", "BottomPadding"], ["left", "LeftPadding"], ["right", "RightPadding"], ["spacing", "Spacing"]]) if (wpsConnectorSafeSet(table, prop, padding[key])) applied.push(`table.padding.${key}`);
  return applied;
}
function wpsConnectorWppFitTableToPage(table, percent = 100) {
  const applied = [];
  try { table.AllowAutoFit = true; applied.push("allowAutoFit"); } catch {}
  try { table.AutoFitBehavior?.(2); applied.push("fitToWindow"); } catch {}
  try { table.PreferredWidthType = 2; applied.push("preferredWidthTypePercent"); } catch {}
  try { table.PreferredWidth = Number(percent) || 100; applied.push("preferredWidthPercent"); } catch {}
  return applied;
}
function wpsConnectorWppSetTableRowHeightRule(table, rule = "auto") {
  const applied = [];
  const value = String(rule).toLowerCase() === "exactly" ? 2 : String(rule).toLowerCase() === "atleast" || String(rule).toLowerCase() === "at_least" ? 1 : 0;
  try { table.Rows.HeightRule = value; applied.push("rows.heightRule"); } catch {}
  if (value === 0) { try { table.Rows.Height = 0; applied.push("rows.heightAuto"); } catch {} }
  const count = Number(wpsConnectorMember(wpsConnectorSafeGet(table, "Rows"), "Count") || 0);
  for (let i = 1; i <= count; i += 1) { try { table.Rows.Item(i).HeightRule = value; } catch {}; if (value === 0) { try { table.Rows.Item(i).Height = 0; } catch {} } }
  return applied;
}
function wpsConnectorWppSetTableTextDirection(table, direction = "horizontal") {
  const applied = [];
  const value = String(direction).toLowerCase() === "vertical" ? 1 : 0;
  const size = wpsConnectorWppTableSize(table);
  try { table.Range.Orientation = value; applied.push("table.range.orientation"); } catch {}
  for (let r = 1; r <= size.rowCount; r += 1) for (let c = 1; c <= size.columnCount; c += 1) { try { table.Cell(r, c).Range.Orientation = value; } catch {}; try { table.Cell(r, c).Range.TextDirection = value; } catch {} }
  applied.push("cells.textDirection");
  return applied;
}
function wpsConnectorWppBuildColumnWidths(columnCount, input = {}) {
  if (Array.isArray(input.columnWidths) || Array.isArray(input.columns)) return input.columnWidths || input.columns;
  const first = Number(input.firstColumnWidth || 0);
  const equal = Number(input.equalDataColumnWidths || 0);
  if (!first && !equal) return [];
  const out = [];
  for (let c = 1; c <= columnCount; c += 1) out.push({ column: c, width: c === 1 && first ? first : equal || first });
  return out;
}
function wpsConnectorWppNormalizeReadWidth(value) {
  const n = Number(value);
  return Number.isFinite(n) ? Math.round(n * 10) / 10 : null;
}
function wpsConnectorWppTableWidthTypeName(value) {
  const numeric = Number(value);
  if (numeric === 1) return "auto";
  if (numeric === 2) return "percent";
  if (numeric === 3) return "points";
  const text = String(value ?? "").trim().toLowerCase();
  if (!text) return undefined;
  if (/auto|automatic/.test(text)) return "auto";
  if (/percent|pct|percentage/.test(text)) return "percent";
  if (/point|points|dxa/.test(text)) return "points";
  return text;
}
function wpsConnectorWppTableWidthTypeValue(value) {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  const text = String(value ?? "").trim().toLowerCase();
  if (/auto|automatic/.test(text)) return 1;
  if (/percent|pct|percentage/.test(text)) return 2;
  if (/point|points|dxa/.test(text)) return 3;
  const numeric = Number(value);
  return Number.isFinite(numeric) ? numeric : value;
}
function wpsConnectorWppFirstDefined(...values) {
  return values.find((value) => value !== undefined && value !== null);
}
function wpsConnectorWppResetTableLayout(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const applied = [];
  if (input.fitToPageWidth !== false) applied.push(...wpsConnectorWppFitTableToPage(table, input.preferredWidthPercent || 100));
  if (input.rowHeightRule !== false) applied.push(...wpsConnectorWppSetTableRowHeightRule(table, input.rowHeightRule || "auto"));
  if (input.horizontalText !== false) applied.push(...wpsConnectorWppSetTableTextDirection(table, "horizontal"));
  if (input.cellPadding) applied.push(...wpsConnectorWppApplyTablePadding(table, input.cellPadding));
  const readback = wpsConnectorWppReadTableFormat({ tableIndex });
  const abnormalRowHeights = (readback.format.rowHeights || []).filter((row) => Number(row.height) >= 999999 || Number(row.height) < 0);
  return { host: "wpp", tableIndex, resetLayout: true, applied, warnings: abnormalRowHeights.length ? [{ code: "ROW_HEIGHT_READBACK_ABNORMAL", rowHeights: abnormalRowHeights }] : [], formatSummary: { rowHeights: readback.format.rowHeights, columnWidths: readback.format.columnWidths } };
}
function wpsConnectorWppReadRowHeights(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input); const { rowCount } = wpsConnectorWppTableSize(table); const rows = [];
  for (let r = 1; r <= rowCount; r += 1) { const row = wpsConnectorSafeGet(table.Rows, "Item", r); rows.push({ row: r, height: wpsConnectorSafeGet(row, "Height"), heightRule: wpsConnectorSafeGet(row, "HeightRule") }); }
  return { host: "wpp", tableIndex, rowHeights: rows };
}
function wpsConnectorWppSetRowHeights(input = {}, diagnostics = null) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const items = input.rowHeights || input.rows || [];
  const applied = [];
  for (const item of items) {
    const rowIndex = wpsConnectorInteger(item.row ?? item.index, "row", 1);
    wpsConnectorWppAssertCell(table, rowIndex, 1);
    const row = table.Rows.Item(rowIndex);
    const heightOk = item.height !== undefined && wpsConnectorWppTrySet(diagnostics, "rowHeights", row, "Height", item.height, "height");
    const ruleOk = item.heightRule !== undefined && wpsConnectorWppTrySet(diagnostics, "rowHeights", row, "HeightRule", item.heightRule, "heightRule");
    if (heightOk || ruleOk) applied.push(rowIndex);
  }
  return { host: "wpp", tableIndex, appliedRows: applied, unsupportedFields: [...(diagnostics?.unsupported || [])], attemptedButUnverified: [...(diagnostics?.attemptedButUnverified || [])] };
}
function wpsConnectorWppReadColumnWidths(input = {}) { const { table, tableIndex } = wpsConnectorWppTable(input); const { columnCount } = wpsConnectorWppTableSize(table); const columns = []; for (let c = 1; c <= columnCount; c += 1) { const column = wpsConnectorSafeGet(table.Columns, "Item", c); columns.push({ column: c, width: wpsConnectorSafeGet(column, "Width") }); } return { host: "wpp", tableIndex, columnWidths: columns }; }
function wpsConnectorWppSetColumnWidths(input = {}, diagnostics = null) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const items = input.columnWidths || input.columns || [];
  const applied = [];
  const results = [];
  const warnings = [];
  if (input.disableAutoFit !== false) { try { table.AllowAutoFit = false; } catch {} }
  for (const item of items) {
    const columnIndex = wpsConnectorInteger(item.column ?? item.index, "column", 1);
    const width = Number(item.width);
    if (!Number.isFinite(width) || width <= 0) wpsConnectorFail("INVALID_ARGUMENT", "column width must be a positive number.", { column: columnIndex, width: item.width });
    wpsConnectorWppAssertCell(table, 1, columnIndex);
    let setOk = false;
    try { const column = table.Columns.Item(columnIndex); setOk = wpsConnectorSafeSet(column, "Width", width); } catch {}
    if (!setOk) { try { table.Columns.Item(columnIndex).SetWidth?.(width, 0); setOk = true; } catch {} }
    wpsConnectorWppRecordSet(diagnostics, "columnWidths.width", setOk);
    if (setOk) applied.push(columnIndex);
    const actual = (() => { try { return wpsConnectorWppNormalizeReadWidth(table.Columns.Item(columnIndex).Width); } catch { return null; } })();
    const expected = wpsConnectorWppNormalizeReadWidth(width);
    const verified = actual !== null && expected !== null && Math.abs(actual - expected) <= Number(input.tolerance || 1.5);
    if (setOk && !verified) {
      warnings.push({ code: "COLUMN_WIDTH_READBACK_MISMATCH", column: columnIndex, expected, actual });
      diagnostics?.attemptedButUnverified?.add("columnWidths.width");
    }
    results.push({ column: columnIndex, requestedWidth: width, actualWidth: actual, applied: setOk, verified });
  }
  return { host: "wpp", tableIndex, appliedColumns: applied, verifiedColumns: results.filter((r) => r.verified).map((r) => r.column), warnings, results, unsupportedFields: [...(diagnostics?.unsupported || [])], attemptedButUnverified: [...(diagnostics?.attemptedButUnverified || [])] };
}
function wpsConnectorXmlAttributes(source = "") {
  const attributes = {};
  const regex = /([A-Za-z_][\w:.-]*)\s*=\s*"([^"]*)"/g;
  let match;
  while ((match = regex.exec(String(source || "")))) attributes[match[1]] = match[2];
  return attributes;
}
function wpsConnectorWppRectsEqual(a = {}, b = {}) {
  return Number(a.startRow) === Number(b.startRow)
    && Number(a.startColumn) === Number(b.startColumn)
    && Number(a.endRow) === Number(b.endRow)
    && Number(a.endColumn) === Number(b.endColumn);
}
function wpsConnectorWppRectsOverlap(a = {}, b = {}) {
  return Number(a.startRow) <= Number(b.endRow) && Number(a.endRow) >= Number(b.startRow)
    && Number(a.startColumn) <= Number(b.endColumn) && Number(a.endColumn) >= Number(b.startColumn);
}
function wpsConnectorWppTableOoxml(table) {
  const range = wpsConnectorSafeGet(table, "Range");
  for (const [owner, label] of [[range, "Range.WordOpenXML"], [table, "Table.WordOpenXML"]]) {
    if (!owner) continue;
    for (const property of ["WordOpenXML", "XML"]) {
      let value = null;
      try { value = owner[property]; } catch { value = null; }
      if (typeof value !== "string" || !/<w:tbl\b/.test(value)) continue;
      return { xml: value, source: `${label}`.replace(/WordOpenXML$/, property) };
    }
  }
  return null;
}
function wpsConnectorWppParseMergedRegionsFromOoxml(ooxml = "") {
  const tableMatch = /<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/.exec(String(ooxml || ""));
  if (!tableMatch) return null;
  const tableXml = tableMatch[0];
  const rows = tableXml.match(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g) || [];
  const regions = [];
  const warnings = [];
  let activeVertical = new Map();
  let maxColumns = 0;
  for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
    const cells = rows[rowIndex].match(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/g) || [];
    let column = 0;
    const nextActiveVertical = new Map();
    for (const cellXml of cells) {
      const tcPrMatch = /<w:tcPr\b[^>]*>([\s\S]*?)<\/w:tcPr>/.exec(cellXml);
      const tcPr = tcPrMatch ? tcPrMatch[1] : "";
      const spanMatch = /<w:gridSpan\b[^>]*?\/?>/.exec(tcPr);
      const spanAttrs = spanMatch ? wpsConnectorXmlAttributes(spanMatch[0]) : {};
      const span = Math.max(1, Number(spanAttrs["w:val"] ?? spanAttrs.val) || 1);
      const vMergeMatch = /<w:vMerge\b[^>]*?\/?>/.exec(tcPr);
      const vAttrs = vMergeMatch ? wpsConnectorXmlAttributes(vMergeMatch[0]) : {};
      const vValue = String(vAttrs["w:val"] ?? vAttrs.val ?? "").toLowerCase();
      const isRestart = Boolean(vMergeMatch) && vValue === "restart";
      const isContinue = Boolean(vMergeMatch) && !isRestart;
      if (isRestart) {
        const region = {
          startRow: rowIndex, startColumn: column,
          endRow: rowIndex, endColumn: column + span - 1,
          rowSpan: 1, columnSpan: span,
        };
        regions.push(region);
        activeVertical.set(column, region);
        nextActiveVertical.set(column, region);
      } else if (isContinue) {
        const region = activeVertical.get(column);
        if (region) {
          if (span !== region.columnSpan) warnings.push(`第 ${rowIndex + 1} 行第 ${column + 1} 列的纵向合并跨度（${span}）与起始行（${region.columnSpan}）不一致。`);
          region.endRow = rowIndex;
          region.rowSpan = region.endRow - region.startRow + 1;
          nextActiveVertical.set(column, region);
        } else {
          warnings.push(`第 ${rowIndex + 1} 行第 ${column + 1} 列存在没有 restart 起点的 vMerge 续行。`);
        }
      } else if (span > 1) {
        regions.push({
          startRow: rowIndex, startColumn: column,
          endRow: rowIndex, endColumn: column + span - 1,
          rowSpan: 1, columnSpan: span,
        });
      }
      column += span;
    }
    activeVertical = nextActiveVertical;
    maxColumns = Math.max(maxColumns, column);
  }
  regions.sort((a, b) => (a.startRow - b.startRow) || (a.startColumn - b.startColumn));
  return { regions, warnings, rowCount: rows.length, columnCount: maxColumns };
}
function wpsConnectorWppReadMergedState(table, tableIndex) {
  const { rowCount, columnCount } = wpsConnectorWppTableSize(table);
  const ooxmlInfo = wpsConnectorWppTableOoxml(table);
  if (ooxmlInfo) {
    const parsed = wpsConnectorWppParseMergedRegionsFromOoxml(ooxmlInfo.xml);
    if (parsed) {
      const mergedCells = parsed.regions.map((region) => ({
        startRow: region.startRow + 1, startColumn: region.startColumn + 1,
        endRow: region.endRow + 1, endColumn: region.endColumn + 1,
        rowSpan: region.rowSpan, columnSpan: region.columnSpan,
      }));
      return {
        mergedCells, readMethod: ooxmlInfo.source, complete: true, verified: true,
        warnings: parsed.warnings || [], rowCount, columnCount,
      };
    }
  }
  const mergedCells = [];
  for (let r = 1; r <= rowCount; r += 1) {
    for (let c = 1; c <= columnCount; c += 1) {
      let cell = null;
      try { cell = table.Cell(r, c); } catch { continue; }
      let endColumn = c;
      while (endColumn + 1 <= columnCount) {
        try { table.Cell(r, endColumn + 1); break; } catch { endColumn += 1; }
      }
      let endRow = r;
      while (endRow + 1 <= rowCount) {
        try { table.Cell(endRow + 1, c); break; } catch { endRow += 1; }
      }
      if (endRow > r || endColumn > c) mergedCells.push({ startRow: r, startColumn: c, endRow, endColumn, rowSpan: endRow - r + 1, columnSpan: endColumn - c + 1 });
    }
  }
  return {
    mergedCells,
    readMethod: "cell-probing",
    complete: false,
    verified: false,
    warnings: ["WPS 宿主未返回 WordOpenXML；合并区域仅通过单元格可寻址性推测，结果可能不完整，无法作为权威回读。"],
    rowCount,
    columnCount,
  };
}
function wpsConnectorWppReadMergedCells(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const state = wpsConnectorWppReadMergedState(table, tableIndex);
  return {
    host: "wpp", tableIndex, indexBase: 1,
    mergedCells: state.mergedCells, count: state.mergedCells.length, mergedCount: state.mergedCells.length,
    partial: false, partialCount: 0, partialMergedCells: [],
    complete: state.complete, truncated: false, verified: state.verified, readMethod: state.readMethod,
    rowCount: state.rowCount, columnCount: state.columnCount, warnings: state.warnings,
  };
}
function wpsConnectorWppUnmergeTableCells(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const { rowCount, columnCount } = wpsConnectorWppTableSize(table);
  const beforeState = wpsConnectorWppReadMergedState(table, tableIndex);
  const targetRegions = [];
  if (Array.isArray(input.mergedCells)) {
    for (const item of input.mergedCells) {
      const startRow = wpsConnectorInteger(item.startRow, "startRow", 1);
      const startColumn = wpsConnectorInteger(item.startColumn, "startColumn", 1);
      const endRow = wpsConnectorInteger(item.endRow, "endRow", 1);
      const endColumn = wpsConnectorInteger(item.endColumn, "endColumn", 1);
      if (endRow < startRow || endColumn < startColumn) wpsConnectorFail("INVALID_ARGUMENT", "unmerge end cell must be after start cell.", { startRow, startColumn, endRow, endColumn });
      wpsConnectorWppAssertCell(table, startRow, startColumn);
      wpsConnectorWppAssertCell(table, endRow, endColumn);
      targetRegions.push({ startRow, startColumn, endRow, endColumn, rowSpan: endRow - startRow + 1, columnSpan: endColumn - startColumn + 1 });
    }
  } else if (input.startRow !== undefined || input.endRow !== undefined || input.startColumn !== undefined || input.endColumn !== undefined) {
    const startRow = wpsConnectorInteger(input.startRow, "startRow", 1);
    const startColumn = wpsConnectorInteger(input.startColumn, "startColumn", 1);
    const endRow = wpsConnectorInteger(input.endRow, "endRow", 1);
    const endColumn = wpsConnectorInteger(input.endColumn, "endColumn", 1);
    if (endRow < startRow || endColumn < startColumn) wpsConnectorFail("INVALID_ARGUMENT", "unmerge end cell must be after start cell.", { startRow, startColumn, endRow, endColumn });
    wpsConnectorWppAssertCell(table, startRow, startColumn);
    wpsConnectorWppAssertCell(table, endRow, endColumn);
    const requested = { startRow, startColumn, endRow, endColumn };
    const intersecting = beforeState.mergedCells.filter((region) => wpsConnectorWppRectsOverlap(region, requested));
    const partially = intersecting.filter((region) => !(
      region.startRow >= requested.startRow && region.endRow <= requested.endRow
      && region.startColumn >= requested.startColumn && region.endColumn <= requested.endColumn
    ));
    if (partially.length) {
      wpsConnectorFail("UNMERGE_PARTIAL_REGION", "Requested range cuts through an existing merged region; specify the full merged region.", { tableIndex, requested, partially });
    }
    targetRegions.push(...intersecting);
  } else if (input.all === true) {
    targetRegions.push(...beforeState.mergedCells);
  } else {
    wpsConnectorFail("INVALID_ARGUMENT", "Provide mergedCells, a start/end rectangle, or all=true to unmerge table cells.", { tableIndex });
  }
  const results = [];
  const warnings = [...(beforeState.warnings || [])];
  for (const target of targetRegions) {
    const overlapping = beforeState.mergedCells.filter((region) => wpsConnectorWppRectsOverlap(region, target));
    const partial = overlapping.filter((region) => !(
      region.startRow >= target.startRow && region.endRow <= target.endRow
      && region.startColumn >= target.startColumn && region.endColumn <= target.endColumn
    ));
    if (partial.length) {
      results.push({ ...target, ok: false, error: "UNMERGE_PARTIAL_REGION", message: "Requested range cuts through an existing merged region; specify the full merged region.", partially: partial, verified: false });
      continue;
    }
    const existing = overlapping.find((region) => wpsConnectorWppRectsEqual(region, target));
    if (!existing) {
      results.push({ ...target, ok: true, alreadyUnmerged: true, changed: false, verified: beforeState.verified });
      continue;
    }
    let anchor = null;
    try { anchor = table.Cell(existing.startRow, existing.startColumn); } catch (error) {
      results.push({ ...target, ok: false, error: "CELL_NOT_FOUND", message: error?.message || String(error), verified: false });
      continue;
    }
    if (typeof anchor?.Split !== "function") {
      results.push({ ...target, ok: false, error: "HOST_UNSUPPORTED", message: "WPS Writer Cell.Split is not available.", verified: false });
      continue;
    }
    try {
      anchor.Split(existing.rowSpan || (existing.endRow - existing.startRow + 1), existing.columnSpan || (existing.endColumn - existing.startColumn + 1));
      results.push({ ...target, ok: true, alreadyUnmerged: false, changed: true });
    } catch (error) {
      results.push({ ...target, ok: false, error: "UNMERGE_FAILED", message: error?.message || String(error), verified: false });
    }
  }
  const afterState = wpsConnectorWppReadMergedState(table, tableIndex);
  for (const result of results) {
    if (!result.ok) { result.verified = false; continue; }
    const remaining = afterState.mergedCells.some((region) => wpsConnectorWppRectsOverlap(region, result));
    result.remainingOverlap = remaining;
    result.verified = afterState.verified && !remaining;
  }
  const targets = targetRegions;
  const unmergedCount = results.filter((item) => item.ok && !item.alreadyUnmerged).length;
  const verified = afterState.verified && results.every((item) => item.verified === true);
  if (!afterState.verified) warnings.push("WordOpenXML 不可用，未能完成取消合并的权威回读确认。");
  if (!verified) warnings.push("取消合并后的原生回读未能确认所有目标区域均已拆开。");
  return {
    host: "wpp", tableIndex, indexBase: 1,
    unmerged: unmergedCount > 0, changed: unmergedCount > 0, verified,
    unmergedCount, unmergedCells: results.filter((item) => item.ok && !item.alreadyUnmerged).map((item) => ({ startRow: item.startRow, startColumn: item.startColumn, endRow: item.endRow, endColumn: item.endColumn, rowSpan: item.rowSpan, columnSpan: item.columnSpan })), remainingMergedCells: afterState.mergedCells,
    remainingMergedCount: afterState.mergedCells.length,
    complete: afterState.complete, readMethod: afterState.readMethod,
    results, warnings,
    rowCount, columnCount,
  };
}
function wpsConnectorWppApplyMergedCells(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const mergedCells = Array.isArray(input.mergedCells) ? input.mergedCells : [];
  const results = [];
  for (let index = 0; index < mergedCells.length; index += 1) {
    const item = mergedCells[index] || {};
    try {
      const result = wpsConnectorWppMergeTableCells({ ...input, ...item, tableIndex });
      results.push({ ...item, index, ok: result.verified === true, ...result });
    } catch (error) {
      results.push({
        ...item, index, ok: false, verified: false,
        error: error?.code || "MERGE_FAILED", message: error?.message || String(error), details: error?.details || null,
      });
    }
  }
  const appliedMergedCells = results.filter((item) => item.ok).length;
  const state = wpsConnectorWppReadMergedState(table, tableIndex);
  const warnings = [...(state.warnings || [])];
  if (appliedMergedCells !== results.length || !state.verified) warnings.push("批量合并未全部通过原生回读确认，请检查每项结果。");
  return {
    host: "wpp", tableIndex, indexBase: 1,
    appliedMergedCells, failedCount: results.length - appliedMergedCells,
    verified: state.verified && results.every((item) => item.verified === true),
    results, mergedCells: state.mergedCells, count: state.mergedCells.length,
    complete: state.complete, readMethod: state.readMethod, warnings,
  };
}
function wpsConnectorWppReadCellFormat(input = {}) { const { table, tableIndex } = wpsConnectorWppTable(input); const row = wpsConnectorInteger(input.row, "row", 1); const column = wpsConnectorInteger(input.col ?? input.column, "col", 1); wpsConnectorWppAssertCell(table, row, column); return { host: "wpp", tableIndex, row, column, format: wpsConnectorWppCellFormat(table.Cell(row, column), row, column) }; }
const WPS_CONNECTOR_WPP_CELL_FORMAT_PASSTHROUGH = new Set(["font", "paragraph", "shading", "borders", "padding", "verticalAlignment", "width", "height", "wrapText", "numberFormat", "numberFormatLocal"]);
const WPS_CONNECTOR_WPP_CELL_FORMAT_BORDER_KEYS = new Set(["border", "borderColor", "borderStyle", "borderWidth"]);
const WPS_CONNECTOR_WPP_CELL_FORMAT_FLAT_MAP = {
  fontName: ["font", "name"], nameFarEast: ["font", "nameFarEast"], nameAscii: ["font", "nameAscii"], fontSize: ["font", "size"], bold: ["font", "bold"], italic: ["font", "italic"], underline: ["font", "underline"], fontColor: ["font", "color"], color: ["font", "color"], highlightColor: ["font", "highlightColor"],
  alignment: ["paragraph", "alignment"], horizontalAlignment: ["paragraph", "alignment"], spaceBefore: ["paragraph", "spaceBefore"], spaceAfter: ["paragraph", "spaceAfter"], lineSpacing: ["paragraph", "lineSpacing"], lineSpacingRule: ["paragraph", "lineSpacingRule"], lineSpacingValue: ["paragraph", "lineSpacingValue"], leftIndent: ["paragraph", "leftIndent"], firstLineIndent: ["paragraph", "firstLineIndent"], rightIndent: ["paragraph", "rightIndent"], wordWrap: ["paragraph", "wordWrap"], keepWithNext: ["paragraph", "keepWithNext"], keepTogether: ["paragraph", "keepTogether"], pageBreakBefore: ["paragraph", "pageBreakBefore"],
  shadingColor: ["shading", "backgroundColor"], backgroundColor: ["shading", "backgroundColor"], foregroundColor: ["shading", "foregroundColor"], texture: ["shading", "texture"], pattern: ["shading", "texture"],
  paddingTop: ["padding", "top"], paddingBottom: ["padding", "bottom"], paddingLeft: ["padding", "left"], paddingRight: ["padding", "right"],
};
const WPS_CONNECTOR_WPP_CELL_FORMAT_BORDER_EDGES = ["top", "left", "bottom", "right"];
const WPS_CONNECTOR_WPP_CELL_FORMAT_BOOLEAN_FIELDS = new Set(["font.bold", "font.italic"]);
function wpsConnectorWppCoerceBoolean(value) {
  if (typeof value === "boolean") return value;
  if (value === -1 || value === 1) return true;
  if (value === 0) return false;
  const text = String(value ?? "").trim().toLowerCase();
  if (["true", "-1", "1", "yes", "on"].includes(text)) return true;
  if (["false", "0", "no", "off"].includes(text)) return false;
  return undefined;
}
// wpp.apply_cell_format accepts the flat keys its sibling tools (wpp.apply_text_format,
// wpp.set_paragraph, wpp.format_table) use. wpsConnectorApplyWppCellFormat only reads the
// nested font/paragraph/shading/borders/padding groups, so flat keys used to be dropped
// without a trace. Normalize them here and report anything unrecognized as unsupported.
function wpsConnectorWppNormalizeCellFormat(format = {}, diagnostics = null) {
  const source = format && typeof format === "object" && !Array.isArray(format) ? format : {};
  const out = {};
  const unknownFields = [];
  const assign = (group, key, value) => {
    if (value === undefined) return;
    if (!out[group] || typeof out[group] !== "object" || Array.isArray(out[group])) out[group] = {};
    if (out[group][key] === undefined) out[group][key] = value;
  };
  // Explicit nested groups win over flat aliases of the same field.
  for (const [key, value] of Object.entries(source)) {
    if (value === undefined) continue;
    if (WPS_CONNECTOR_WPP_CELL_FORMAT_PASSTHROUGH.has(key)) out[key] = value;
  }
  for (const [key, value] of Object.entries(source)) {
    if (value === undefined) continue;
    if (WPS_CONNECTOR_WPP_CELL_FORMAT_PASSTHROUGH.has(key)) continue;
    if (WPS_CONNECTOR_WPP_CELL_FORMAT_BORDER_KEYS.has(key)) continue;
    const target = WPS_CONNECTOR_WPP_CELL_FORMAT_FLAT_MAP[key];
    if (!target) { unknownFields.push(key); continue; }
    const path = `${target[0]}.${target[1]}`;
    if (WPS_CONNECTOR_WPP_CELL_FORMAT_BOOLEAN_FIELDS.has(path)) {
      // wpsConnectorApplyWppRangeFormat only writes booleans; "true"/1/-1 used to be dropped silently.
      const coerced = wpsConnectorWppCoerceBoolean(value);
      if (coerced === undefined) { unknownFields.push(key); continue; }
      assign(target[0], target[1], coerced);
      continue;
    }
    assign(target[0], target[1], value);
  }
  if (source.border !== undefined || source.borderColor !== undefined || source.borderStyle !== undefined || source.borderWidth !== undefined) {
    const item = {};
    if (source.borderStyle !== undefined) item.lineStyle = source.borderStyle;
    if (source.borderWidth !== undefined) item.lineWidth = source.borderWidth;
    if (source.borderColor !== undefined) item.color = source.borderColor;
    const existing = out.borders && typeof out.borders === "object" && !Array.isArray(out.borders) ? out.borders : {};
    const next = { ...existing };
    // border:true/false is the enable switch; without it a style-only request still turns borders on.
    if (source.border !== undefined && source.border !== null) next.enable = wpsConnectorBoolFormat(source.border) || source.border === true || source.border === 1 || source.border === -1;
    else if (Object.keys(item).length) next.enable = true;
    if (Object.keys(item).length) {
      const edges = {};
      for (const edge of WPS_CONNECTOR_WPP_CELL_FORMAT_BORDER_EDGES) edges[edge] = { ...item };
      next.edges = { ...(existing.edges || {}), ...edges };
    }
    out.borders = next;
  }
  if (unknownFields.length && diagnostics?.unsupported instanceof Set) {
    for (const key of unknownFields) diagnostics.unsupported.add(`cells.${key}`);
  }
  return { format: out, unknownFields };
}
function wpsConnectorWppApplyCellFormat(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const row = wpsConnectorInteger(input.row, "row", 1);
  const column = wpsConnectorInteger(input.col ?? input.column, "col", 1);
  wpsConnectorWppAssertCell(table, row, column);
  const diagnostics = { attempted: new Set(), unsupported: new Set(), attemptedButUnverified: new Set() };
  const normalized = wpsConnectorWppNormalizeCellFormat(input.format || {}, diagnostics);
  const applied = wpsConnectorApplyWppCellFormat(table.Cell(row, column), normalized.format, diagnostics);
  return { host: "wpp", tableIndex, row, column, applied, unsupportedFields: [...diagnostics.unsupported], attemptedButUnverified: [...diagnostics.attemptedButUnverified], attemptedFields: [...diagnostics.attempted], unknownFields: normalized.unknownFields };
}
function wpsConnectorWppReadTableFormat(input = {}) {
  if (input.summaryOnly === true || Array.isArray(input.cells) || Array.isArray(input.fields) || input.startRow !== undefined || input.endRow !== undefined || input.startCol !== undefined || input.endCol !== undefined || input.startColumn !== undefined || input.endColumn !== undefined) {
    if (Array.isArray(input.cells) && input.cells.length) return wpsConnectorWppReadTableFormatSample(input);
    if ([input.startRow, input.endRow, input.startCol, input.endCol, input.startColumn, input.endColumn].some((value) => value !== undefined)) return wpsConnectorWppReadTableFormatRange(input);
    const structure = wpsConnectorWppReadTableStructure({ tableIndex: input.tableIndex, includeMergedCells: false });
    return { ...structure, summaryOnly: true, fields: input.fields || [] };
  }
  const { table, tableIndex } = wpsConnectorWppTable(input); const size = wpsConnectorWppTableSize(table); const cells = [];
  for (let r = 1; r <= size.rowCount; r += 1) for (let c = 1; c <= size.columnCount; c += 1) { try { cells.push(wpsConnectorWppCellFormat(table.Cell(r, c), r, c)); } catch {} }
  const tableRange = wpsConnectorSafeGet(table, "Range");
  const rangeFormat = wpsConnectorWppRangeFormat(tableRange);
  const preferredWidthType = wpsConnectorSafeGet(table, "PreferredWidthType");
  const allowAutoFit = wpsConnectorSafeGet(table, "AllowAutoFit");
  const headerRow = (() => { try { return table.Rows?.Item?.(1); } catch { return null; } })();
  const headingFormat = headerRow ? wpsConnectorSafeGet(headerRow, "HeadingFormat") : undefined;
  const repeatHeaderRows = headingFormat === undefined || headingFormat === null ? undefined : wpsConnectorBoolFormat(headingFormat);
  const preferredWidth = wpsConnectorSafeGet(table, "PreferredWidth");
  const tableWidth = wpsConnectorWppFirstDefined(wpsConnectorSafeGet(table, "Width"), preferredWidth);
  const format = {
    table: {
      style: wpsConnectorWppStyleName(wpsConnectorSafeGet(table, "Style")),
      styleBuiltIn: wpsConnectorSafeGet(table, "StyleBuiltIn"),
      alignment: wpsConnectorSafeGet(wpsConnectorSafeGet(tableRange, "ParagraphFormat"), "Alignment"),
      width: tableWidth,
      tableWidth: tableWidth,
      tableWidthType: wpsConnectorWppTableWidthTypeName(preferredWidthType),
      allowAutoFit,
      autoFit: wpsConnectorBoolFormat(allowAutoFit) ? "window" : wpsConnectorSafeGet(table, "AutoFit") ?? allowAutoFit,
      repeatHeaderRows,
      preferredWidth,
      preferredWidthType,
      fontName: rangeFormat.font?.name,
      fontSize: rangeFormat.font?.size,
      fontColor: rangeFormat.font?.color,
      bold: rangeFormat.font?.bold,
      italic: rangeFormat.font?.italic,
      shadingColor: rangeFormat.shading?.backgroundColor,
      padding: { top: wpsConnectorSafeGet(table, "TopPadding"), bottom: wpsConnectorSafeGet(table, "BottomPadding"), left: wpsConnectorSafeGet(table, "LeftPadding"), right: wpsConnectorSafeGet(table, "RightPadding"), spacing: wpsConnectorSafeGet(table, "Spacing") },
      borders: wpsConnectorBorderFormat(wpsConnectorSafeGet(table, "Borders")),
    },
    rowHeights: wpsConnectorWppReadRowHeights(input).rowHeights,
    columnWidths: wpsConnectorWppReadColumnWidths(input).columnWidths,
    mergedCells: wpsConnectorWppReadMergedCells(input).mergedCells,
    cells,
    ...size,
  };
  return { host: "wpp", tableIndex, format };
}

function wpsConnectorWppSelectedTableIndex() {
  const app = wpsConnectorApp();
  const tables = app.ActiveDocument?.Tables;
  const selectionRange = app.Selection?.Range;
  if (!tables || !selectionRange) return null;
  let selectionStart = Number(wpsConnectorCall(selectionRange.Start));
  let selectionEnd = Number(wpsConnectorCall(selectionRange.End));
  if (!Number.isFinite(selectionStart) || !Number.isFinite(selectionEnd)) {
    selectionStart = null;
    selectionEnd = null;
  }
  const count = Number(wpsConnectorMember(tables, "Count") || 0);
  for (let oneBased = 1; oneBased <= count; oneBased += 1) {
    try {
      const table = tables.Item(oneBased);
      const range = wpsConnectorSafeGet(table, "Range");
      const start = Number(wpsConnectorCall(wpsConnectorSafeGet(range, "Start")));
      const end = Number(wpsConnectorCall(wpsConnectorSafeGet(range, "End")));
      if (Number.isFinite(selectionStart) && Number.isFinite(selectionEnd) && Number.isFinite(start) && Number.isFinite(end)
        && selectionStart >= start && selectionEnd <= end) return oneBased - 1;
    } catch {
      // Continue checking other tables; WPS may reject a range in a merged table.
    }
  }
  try {
    const selectedTables = wpsConnectorSafeGet(selectionRange, "Tables");
    if (Number(wpsConnectorMember(selectedTables, "Count") || 0) > 0) {
      const selected = selectedTables.Item(1);
      const selectedRange = wpsConnectorSafeGet(selected, "Range");
      const start = Number(wpsConnectorCall(wpsConnectorSafeGet(selectedRange, "Start")));
      const end = Number(wpsConnectorCall(wpsConnectorSafeGet(selectedRange, "End")));
      for (let oneBased = 1; oneBased <= count; oneBased += 1) {
        const table = tables.Item(oneBased);
        const range = wpsConnectorSafeGet(table, "Range");
        if (Number(wpsConnectorCall(wpsConnectorSafeGet(range, "Start"))) === start
          && Number(wpsConnectorCall(wpsConnectorSafeGet(range, "End"))) === end) return oneBased - 1;
      }
    }
  } catch {
    // Selection table discovery is best effort; callers receive a typed error below.
  }
  return null;
}

function wpsConnectorWppTemplateTableIndex(input = {}) {
  const target = String(input.target || "Selection");
  if (target === "Selection") {
    const index = wpsConnectorWppSelectedTableIndex();
    if (index === null) wpsConnectorFail("SELECTION_TABLE_NOT_FOUND", "当前 WPS Writer 选区不在表格内，请先选中一个表格。", { target });
    return index;
  }
  if (target === "First") return 0;
  const index = Number(input.tableIndex);
  if (!Number.isInteger(index) || index < 0) wpsConnectorFail("INVALID_ARGUMENT", "tableIndex must be a 0-based non-negative number.", { tableIndex: input.tableIndex });
  return index;
}

function wpsConnectorWppCaptureTableFormat(input = {}) {
  const tableIndex = wpsConnectorWppTemplateTableIndex(input);
  const read = wpsConnectorWppReadTableFormat({ tableIndex: tableIndex + 1 });
  return {
    ...read,
    captured: true,
    tableIndex,
    oneBasedTableIndex: tableIndex + 1,
    source: { target: input.target || "Selection", tableIndex },
  };
}

function wpsConnectorWppFormatSignature(format = {}) {
  format = wpsConnectorWppNormalizeCellFormat(format).format;
  return JSON.stringify({
    font: format.font || {},
    paragraph: format.paragraph || {},
    shading: format.shading || {},
    borders: format.borders || {},
    verticalAlignment: format.verticalAlignment,
    padding: format.padding || {},
    width: format.width,
    height: format.height,
    numberFormat: format.numberFormat,
    numberFormatLocal: format.numberFormatLocal,
    wrapText: format.wrapText,
    horizontalAlignment: format.horizontalAlignment,
  });
}
function wpsConnectorWppApplyCellFormatGroups(table, tableIndex, cells, options = {}) {
  const groups = new Map();
  for (const cell of cells || []) {
    const key = wpsConnectorWppFormatSignature(cell);
    if (!groups.has(key)) groups.set(key, { format: cell, targets: [] });
    groups.get(key).targets.push({ row: cell.row, column: cell.column });
  }
  const applied = [];
  const summaries = [];
  for (const group of groups.values()) {
    const result = wpsConnectorWppFormatTableCells(table, tableIndex, group.targets, group.format, { fastPath: true, mergedCells: options.mergedCells, diagnostics: options.diagnostics });
    applied.push(...(result.acceptedFields || []).map((field) => `cells:${field}`));
    summaries.push({ affectedCells: result.affectedCells, fastPath: result.fastPath, hostCallsSaved: result.hostCallsSaved, fallbackCellCount: result.fallbackCellCount, acceptedFields: result.acceptedFields, unsupportedFields: result.unsupportedFields, attemptedButUnverified: result.attemptedButUnverified });
  }
  return { applied, summaries };
}
function wpsConnectorWppApplyTableFormat(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input); const format = input.format || {}; const applied = [];
  const diagnostics = { attempted: new Set(), unsupported: new Set(), attemptedButUnverified: new Set() };
  // Normalize cells[].format once so grouping, the fallback retry and the
  // readback mismatch check all see the same nested shape.
  if (Array.isArray(format.cells)) {
    format.cells = format.cells.map((cell) => {
      if (!cell || typeof cell !== "object") return cell;
      const normalized = wpsConnectorWppNormalizeCellFormat(cell, diagnostics);
      return { row: cell.row, column: cell.column, ...normalized.format };
    });
  }
  const tf = format.table || {};
  const tryTableSet = (field, property, value) => {
    if (value === undefined || value === null) return false;
    const ok = wpsConnectorWppTrySet(diagnostics, "table", table, property, value, field);
    if (ok) applied.push(`table.${field}`);
    return ok;
  };
  tryTableSet("style", "Style", tf.style);
  tryTableSet("styleBuiltIn", "StyleBuiltIn", tf.styleBuiltIn);
  tryTableSet("allowAutoFit", "AllowAutoFit", tf.allowAutoFit);
  if (tf.autoFit !== undefined && tf.autoFit !== null) {
    const autoFitText = String(tf.autoFit).trim().toLowerCase();
    const fitToWindow = tf.autoFit === true || ["window", "autofitwindow", "2"].includes(autoFitText);
    let autoFitApplied = false;
    if (fitToWindow) {
      autoFitApplied = wpsConnectorSafeSet(table, "AllowAutoFit", true) || autoFitApplied;
      try { table.AutoFitBehavior?.(2); autoFitApplied = true; } catch {}
      if (!autoFitApplied) autoFitApplied = wpsConnectorSafeSet(table, "AutoFit", true);
    } else {
      autoFitApplied = wpsConnectorSafeSet(table, "AllowAutoFit", false) || autoFitApplied;
      try { table.AutoFitBehavior?.(0); autoFitApplied = true; } catch {}
      if (!autoFitApplied) autoFitApplied = wpsConnectorSafeSet(table, "AutoFit", false);
    }
    wpsConnectorWppRecordSet(diagnostics, "table.autoFit", autoFitApplied);
    if (autoFitApplied) applied.push("table.autoFit");
  }
  if (typeof tf.repeatHeaderRows === "boolean") {
    let repeatHeaderApplied = false;
    try { repeatHeaderApplied = wpsConnectorSafeSet(table.Rows?.Item?.(1), "HeadingFormat", tf.repeatHeaderRows ? -1 : 0); } catch {}
    wpsConnectorWppRecordSet(diagnostics, "table.repeatHeaderRows", repeatHeaderApplied);
    if (repeatHeaderApplied) applied.push("table.repeatHeaderRows");
  }
  const preferredWidthType = tf.preferredWidthType !== undefined ? tf.preferredWidthType : wpsConnectorWppTableWidthTypeValue(tf.tableWidthType);
  tryTableSet("preferredWidthType", "PreferredWidthType", preferredWidthType);
  const requestedWidth = wpsConnectorWppFirstDefined(tf.preferredWidth, tf.tableWidth, tf.width);
  if (requestedWidth !== undefined) {
    const widthField = tf.preferredWidth !== undefined ? "preferredWidth" : tf.tableWidth !== undefined ? "tableWidth" : "width";
    tryTableSet(widthField, "PreferredWidth", requestedWidth);
  }
  if (tf.tableWidthType !== undefined && preferredWidthType === undefined) {
    wpsConnectorWppRecordSet(diagnostics, "table.tableWidthType", false);
  } else if (tf.tableWidthType !== undefined) {
    diagnostics.attempted.add("table.tableWidthType");
  }
  const tableRange = wpsConnectorSafeGet(table, "Range");
  const tableRangeFormat = {
    font: {
      name: tf.fontName,
      size: tf.fontSize,
      color: tf.fontColor,
      bold: tf.bold,
      italic: tf.italic,
      underline: tf.underline,
      highlightColor: tf.highlightColor,
    },
    shading: { backgroundColor: tf.shadingColor },
  };
  const tableRangeApplied = wpsConnectorApplyWppRangeFormat(tableRange, tableRangeFormat, diagnostics, "table");
  tableRangeApplied.forEach((field) => applied.push(`table.${field}`));
  for (const [field, rangeField, value] of [
    ["fontName", "font.name", tf.fontName],
    ["fontSize", "font.size", tf.fontSize],
    ["fontColor", "font.color", tf.fontColor],
    ["bold", "font.bold", tf.bold],
    ["italic", "font.italic", tf.italic],
    ["shadingColor", "shading.backgroundColor", tf.shadingColor],
  ]) {
    if (value !== undefined && value !== null) wpsConnectorWppRecordSet(diagnostics, `table.${field}`, tableRangeApplied.includes(rangeField));
  }
  applied.push(...wpsConnectorApplyBorderFormat(wpsConnectorSafeGet(table, "Borders"), tf.borders, diagnostics, "table.borders"));
  const padding = tf.padding || {};
  for (const [key, prop] of [["top", "TopPadding"], ["bottom", "BottomPadding"], ["left", "LeftPadding"], ["right", "RightPadding"], ["spacing", "Spacing"]]) if (wpsConnectorWppTrySet(diagnostics, "table.padding", table, prop, padding[key], key)) applied.push(`table.padding.${key}`);
  if (tf.alignment !== undefined || tf.horizontalAlignment !== undefined) {
    const paragraph = wpsConnectorSafeGet(tableRange, "ParagraphFormat");
    if (wpsConnectorWppTrySet(diagnostics, "table", paragraph, "Alignment", wpsConnectorWppAlignment(tf.alignment ?? tf.horizontalAlignment), "alignment")) applied.push("table.alignment");
  }
  if (format.rowHeights) applied.push(...wpsConnectorWppSetRowHeights({ tableIndex, rowHeights: format.rowHeights }, diagnostics).appliedRows.map((r) => `row:${r}:height`));
  if (format.columnWidths) applied.push(...wpsConnectorWppSetColumnWidths({ tableIndex, columnWidths: format.columnWidths }, diagnostics).appliedColumns.map((c) => `column:${c}:width`));
  // A newly inserted table is known to be unmerged. Avoid the expensive
  // table.Cell(row, column) probe on WPS Writer; callers may provide the
  // target table's known merge map when one is available.
  const mergedCells = Array.isArray(input.mergedCells)
    ? input.mergedCells
    : input.skipMergedCellScan === true
      ? []
      : (() => { try { return wpsConnectorWppReadMergedCells({ tableIndex }).mergedCells || []; } catch { return []; } })();
  const grouped = wpsConnectorWppApplyCellFormatGroups(table, tableIndex, format.cells || [], { mergedCells, diagnostics });
  applied.push(...grouped.applied);
  if (format.mergedCells) {
    const mergeResult = wpsConnectorWppApplyMergedCells({ tableIndex, mergedCells: format.mergedCells });
    applied.push(`merged:${mergeResult.appliedMergedCells}`);
    for (const item of mergeResult.results || []) if (!item.ok) wpsConnectorWppRecordSet(diagnostics, "mergedCells", false);
  }
  let verification = null;
  let verificationRetry = null;
  const verifyCells = Array.isArray(input.verifyCells) ? input.verifyCells : [];
  if (input.verify !== false && verifyCells.length) {
    verification = wpsConnectorWppReadTableFormatSample({ tableIndex, cells: verifyCells, fields: input.verifyFields || [] });
    const mismatches = wpsConnectorWppFormatReadbackMismatches(format.cells || [], verification.cells || []);
    const formatCells = Array.isArray(format.cells) ? format.cells : [];
    if (mismatches.length && input.retryOnVerificationMismatch !== false && formatCells.length) {
      const mismatchKeys = new Set(mismatches.filter((item) => Number.isInteger(Number(item.row)) && Number.isInteger(Number(item.column))).map((item) => `${item.row}:${item.column}`));
      const retryCells = formatCells.filter((cell) => mismatchKeys.has(`${cell.row}:${cell.column}`));
      const fallbackGroups = new Map();
      for (const cell of retryCells) {
        const key = wpsConnectorWppFormatSignature(cell);
        if (!fallbackGroups.has(key)) fallbackGroups.set(key, { format: cell, targets: [] });
        fallbackGroups.get(key).targets.push({ row: cell.row, column: cell.column });
      }
      const fallbackSummaries = [];
      for (const group of fallbackGroups.values()) {
        const fallback = wpsConnectorWppFormatTableCells(table, tableIndex, group.targets, group.format, { fastPath: false, mergedCells, continueOnError: true, diagnostics });
        applied.push(...(fallback.acceptedFields || []).map((field) => `cells:fallback:${field}`));
        fallbackSummaries.push({ ...fallback, fastPath: "per-cell-fallback" });
      }
      verification = wpsConnectorWppReadTableFormatSample({ tableIndex, cells: verifyCells, fields: input.verifyFields || [] });
      verificationRetry = { attempted: true, mismatchCountBefore: mismatches.length, retryCellCount: retryCells.length, fallbackCellCount: fallbackSummaries.reduce((sum, item) => sum + Number(item.affectedCells || 0), 0), formatGroups: fallbackSummaries, mismatchesAfter: wpsConnectorWppFormatReadbackMismatches(retryCells, verification.cells || []) };
    }
  }
  return { host: "wpp", tableIndex, applied, mergedCellScan: input.skipMergedCellScan === true ? "skipped" : Array.isArray(input.mergedCells) ? "provided" : "performed", formatGroups: [...grouped.summaries, ...(verificationRetry?.formatGroups || [])], verification, verificationRetry, unsupportedFields: [...diagnostics.unsupported], attemptedButUnverified: [...diagnostics.attemptedButUnverified], attemptedFields: [...diagnostics.attempted], ...wpsConnectorWppTableSize(table) };
}

function wpsConnectorWppExpectedRangeFields(format = {}) {
  const fields = [];
  const font = format.font || {};
  for (const key of ["name", "nameFarEast", "nameAscii", "size", "bold", "italic", "underline", "color", "highlightColor"]) {
    if (font[key] !== undefined && font[key] !== null) fields.push(`font.${key}`);
  }
  const paragraph = format.paragraph || {};
  for (const key of ["alignment", "spaceBefore", "spaceAfter", "lineSpacing", "lineSpacingRule", "leftIndent", "firstLineIndent", "rightIndent", "wordWrap", "keepWithNext", "keepTogether", "pageBreakBefore"]) {
    if (paragraph[key] !== undefined && paragraph[key] !== null) fields.push(`paragraph.${key}`);
  }
  const shading = format.shading || {};
  for (const key of ["backgroundColor", "foregroundColor", "texture"]) {
    if (shading[key] !== undefined && shading[key] !== null) fields.push(`shading.${key}`);
  }
  if (format.borders?.enable !== undefined && format.borders?.enable !== null) fields.push("borders.enable");
  if (format.verticalAlignment !== undefined && format.verticalAlignment !== null) fields.push("cells.verticalAlignment");
  for (const key of ["top", "bottom", "left", "right"]) if (format.padding?.[key] !== undefined && format.padding?.[key] !== null) fields.push(`cells.padding.${key}`);
  return fields;
}
function wpsConnectorWppTableBounds(input = {}, table) {
  const size = wpsConnectorWppTableSize(table);
  const startRow = wpsConnectorInteger(input.startRow ?? 1, "startRow", 1);
  const endRow = wpsConnectorInteger(input.endRow ?? size.rowCount, "endRow", 1);
  const startCol = wpsConnectorInteger(input.startCol ?? input.startColumn ?? 1, "startCol", 1);
  const endCol = wpsConnectorInteger(input.endCol ?? input.endColumn ?? size.columnCount, "endCol", 1);
  if (endRow < startRow || endCol < startCol || endRow > size.rowCount || endCol > size.columnCount) {
    wpsConnectorFail("INVALID_ARGUMENT", "Table range is outside table bounds.", { startRow, endRow, startCol, endCol, ...size });
  }
  return { ...size, startRow, endRow, startCol, endCol };
}
function wpsConnectorWppRectangularTargetBounds(targets) {
  const rows = [...new Set(targets.map((item) => item.row))].sort((a, b) => a - b);
  const columns = [...new Set(targets.map((item) => item.column))].sort((a, b) => a - b);
  if (!rows.length || !columns.length || rows.length * columns.length !== targets.length) return null;
  for (const row of rows) for (const column of columns) if (!targets.some((item) => item.row === row && item.column === column)) return null;
  return { startRow: rows[0], endRow: rows[rows.length - 1], startCol: columns[0], endCol: columns[columns.length - 1] };
}
function wpsConnectorWppTargetRectangles(targets) {
  const remaining = new Set((targets || []).map((target) => `${target.row}:${target.column}`));
  const ordered = () => [...remaining].map((key) => key.split(":").map(Number)).sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const rectangles = [];
  while (remaining.size) {
    const [startRow, startCol] = ordered()[0];
    let endCol = startCol;
    while (remaining.has(`${startRow}:${endCol + 1}`)) endCol += 1;
    let endRow = startRow;
    while (true) {
      const nextRow = endRow + 1;
      let complete = true;
      for (let column = startCol; column <= endCol; column += 1) if (!remaining.has(`${nextRow}:${column}`)) { complete = false; break; }
      if (!complete) break;
      endRow = nextRow;
    }
    rectangles.push({ startRow, endRow, startCol, endCol });
    for (let row = startRow; row <= endRow; row += 1) for (let column = startCol; column <= endCol; column += 1) remaining.delete(`${row}:${column}`);
  }
  return rectangles;
}
function wpsConnectorWppTableRanges(table, bounds) {
  const ranges = [];
  const fullWidth = bounds.startCol === 1 && bounds.endCol === bounds.columnCount;
  const fullHeight = bounds.startRow === 1 && bounds.endRow === bounds.rowCount;
  try {
    if (fullWidth && fullHeight && table.Range) return [{ range: table.Range, startRow: bounds.startRow, endRow: bounds.endRow, startCol: bounds.startCol, endCol: bounds.endCol }];
    // A document range spanning the first and last target cells lets Word/WPS
    // apply font, paragraph, shading and border properties in one host call.
    // Row/column collection ranges remain the compatibility fallback below.
    const startCell = table.Cell(bounds.startRow, bounds.startCol);
    const endCell = table.Cell(bounds.endRow, bounds.endCol);
    const startRange = wpsConnectorSafeGet(startCell, "Range");
    const endRange = wpsConnectorSafeGet(endCell, "Range");
    const start = Number(wpsConnectorSafeGet(startRange, "Start"));
    const end = Number(wpsConnectorSafeGet(endRange, "End"));
    const document = wpsConnectorApp().ActiveDocument;
    if (document?.Range && Number.isFinite(start) && Number.isFinite(end) && end >= start) {
      const range = document.Range(start, end);
      if (range) return [{ range, startRow: bounds.startRow, endRow: bounds.endRow, startCol: bounds.startCol, endCol: bounds.endCol }];
    }
    if (fullWidth) {
      for (let row = bounds.startRow; row <= bounds.endRow; row += 1) {
        const range = wpsConnectorSafeGet(table.Rows, "Item", row)?.Range;
        if (range) ranges.push({ range, startRow: row, endRow: row, startCol: bounds.startCol, endCol: bounds.endCol });
      }
      if (ranges.length === bounds.endRow - bounds.startRow + 1) return ranges;
      ranges.length = 0;
    }
    if (fullHeight) {
      for (let column = bounds.startCol; column <= bounds.endCol; column += 1) {
        const range = wpsConnectorSafeGet(table.Columns, "Item", column)?.Range;
        if (range) ranges.push({ range, startRow: bounds.startRow, endRow: bounds.endRow, startCol: column, endCol: column });
      }
      if (ranges.length === bounds.endCol - bounds.startCol + 1) return ranges;
      ranges.length = 0;
    }
  } catch {}
  return ranges;
}
function wpsConnectorWppFormatTableCells(table, tableIndex, targets, format = {}, options = {}) {
  const started = Date.now();
  const results = [];
  let affectedCells = 0;
  const accepted = new Set();
  const diagnostics = options.diagnostics || { attempted: new Set(), unsupported: new Set(), attemptedButUnverified: new Set() };
  // Flat aliases (bold/fontColor/horizontalAlignment/shadingColor/...) are what
  // sibling Writer tools and docs use. Normalize them the same way
  // wpp.apply_cell_format does so format_table_range/rows/columns apply them
  // instead of silently dropping them; unknown keys are reported, never applied.
  const normalized = wpsConnectorWppNormalizeCellFormat(format, diagnostics);
  format = normalized.format;
  const unknownFields = normalized.unknownFields;
  const rectangles = wpsConnectorWppTargetRectangles(targets);
  const rangeFormat = { font: format.font, paragraph: format.paragraph, shading: format.shading, borders: format.borders, verticalAlignment: format.verticalAlignment, padding: format.padding };
  const hasRangeFormat = Object.values(rangeFormat).some((value) => value && Object.keys(value).length);
  const mergedCells = Array.isArray(options.mergedCells) ? options.mergedCells : (() => { try { return wpsConnectorWppReadMergedCells({ tableIndex }).mergedCells || []; } catch { return []; } })();
  const targetTouchesMerged = mergedCells.some((merge) => targets.some((target) => target.row >= merge.startRow && target.row <= merge.endRow && target.column >= merge.startColumn && target.column <= merge.endColumn));
  const ranges = !options.dryRun && options.fastPath !== false && !targetTouchesMerged && hasRangeFormat
    ? rectangles.flatMap((rectangle) => wpsConnectorWppTableRanges(table, { ...rectangle, ...wpsConnectorWppTableSize(table) }))
    : [];
  const targetRanges = new Map();
  const expectedRangeFields = wpsConnectorWppExpectedRangeFields(format);
  for (const segment of ranges) {
    const segmentTargets = targets.filter((target) => target.row >= segment.startRow && target.row <= segment.endRow && target.column >= segment.startCol && target.column <= segment.endCol);
    const segmentApplied = wpsConnectorApplyWppRangeCellFormat(segment.range, rangeFormat, diagnostics);
    segmentApplied.forEach((item) => accepted.add(item));
    for (const target of segmentTargets) targetRanges.set(`${target.row}:${target.column}`, segmentApplied);
  }
  const cellOnlyFormat = { verticalAlignment: format.verticalAlignment, padding: format.padding, width: format.width, height: format.height };
  const hasCellOnlyFormat = Object.values(cellOnlyFormat).some((value) => value && Object.keys(value).length);
  let fallbackCellCount = 0;
  for (const target of targets) {
    try {
      const rangeApplied = targetRanges.get(`${target.row}:${target.column}`);
      const rangeComplete = Array.isArray(rangeApplied) && expectedRangeFields.every((field) => rangeApplied.includes(field));
      if (!options.dryRun && rangeComplete) {
        affectedCells += 1;
        if (options.includeResults) results.push({ row: target.row, column: target.column, ok: true, applied: rangeApplied });
        continue;
      }
      wpsConnectorWppAssertCell(table, target.row, target.column);
      // Some WPS builds expose a range object but silently ignore one or more
      // setters. Retry the complete cell format when the fast range path is
      // incomplete so a reported success always has a real host write behind it.
      const applied = options.dryRun ? [] : (rangeComplete ? (hasCellOnlyFormat ? wpsConnectorApplyWppCellFormat(table.Cell(target.row, target.column), cellOnlyFormat, diagnostics) : []) : wpsConnectorApplyWppCellFormat(table.Cell(target.row, target.column), format, diagnostics));
      if (!options.dryRun && rangeApplied && !rangeComplete) fallbackCellCount += 1;
      if (rangeApplied) rangeApplied.forEach((item) => applied.push(item));
      if (!options.dryRun && Object.keys(format).length > 0 && applied.length === 0 && diagnostics.unsupported.size === 0) wpsConnectorFail("TABLE_FORMAT_NOT_APPLIED", "WPS Writer 未接受表格格式设置。", { row: target.row, column: target.column, format });
      applied.forEach((item) => accepted.add(item));
      affectedCells += 1;
      if (options.includeResults) results.push({ row: target.row, column: target.column, ok: true, applied });
    } catch (error) {
      const details = wpsConnectorErrorDetails(error, "cell_format");
      if (options.includeResults) results.push({ row: target.row, column: target.column, ok: false, error: details });
      if (!options.continueOnError) throw error;
    }
  }
  const fastPath = ranges.length ? (ranges.length === 1 ? "table-range" : "segmented-range") : "per-cell";
  for (const [key, value] of [["numberFormat", format.numberFormat], ["numberFormatLocal", format.numberFormatLocal]]) {
    if (value !== undefined && value !== null) wpsConnectorWppRecordSet(diagnostics, `cells.${key}`, false);
  }
  const out = { host: "wpp", applied: !options.dryRun && accepted.size > 0, dryRun: Boolean(options.dryRun), fastPath, hostCallsSaved: ranges.length ? Math.max(0, targets.length - ranges.length - fallbackCellCount) : 0, fallbackCellCount, affectedCells, acceptedFields: [...accepted], unsupportedFields: [...diagnostics.unsupported], attemptedButUnverified: [...diagnostics.attemptedButUnverified], unknownFields: [...unknownFields], durationMs: Date.now() - started };
  if (targetTouchesMerged) out.fallbackReason = "mergedCells";
  else if (!ranges.length && options.fastPath !== false && rectangles.length && hasRangeFormat) out.fallbackReason = "range-unavailable";
  if (options.includeResults) out.results = results;
  return out;
}
function wpsConnectorWppFormatTableRange(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const bounds = wpsConnectorWppTableBounds(input, table);
  const targets = [];
  for (let row = bounds.startRow; row <= bounds.endRow; row += 1) for (let column = bounds.startCol; column <= bounds.endCol; column += 1) targets.push({ row, column });
  return { ...wpsConnectorWppFormatTableCells(table, tableIndex, targets, input.format || {}, input), affectedRange: { startRow: bounds.startRow, endRow: bounds.endRow, startCol: bounds.startCol, endCol: bounds.endCol } };
}
function wpsConnectorWppFormatTableRows(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const size = wpsConnectorWppTableSize(table);
  const rows = (Array.isArray(input.rows) ? input.rows : [input.row]).map((row) => wpsConnectorInteger(row, "rows[]", 1));
  const startCol = wpsConnectorInteger(input.startCol ?? input.startColumn ?? 1, "startCol", 1);
  const endCol = wpsConnectorInteger(input.endCol ?? input.endColumn ?? size.columnCount, "endCol", 1);
  if (!rows.length || rows.some((row) => row > size.rowCount) || endCol < startCol || endCol > size.columnCount) wpsConnectorFail("INVALID_ARGUMENT", "Table row format target is outside table bounds.", { rows, startCol, endCol, ...size });
  const targets = [];
  for (const row of rows) for (let column = startCol; column <= endCol; column += 1) targets.push({ row, column });
  return { ...wpsConnectorWppFormatTableCells(table, tableIndex, targets, input.format || {}, input), rows, affectedRange: { rows, startCol, endCol } };
}
function wpsConnectorWppFormatTableColumns(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const size = wpsConnectorWppTableSize(table);
  const columns = (Array.isArray(input.columns) ? input.columns : [input.column ?? input.col]).map((column) => wpsConnectorInteger(column, "columns[]", 1));
  const startRow = wpsConnectorInteger(input.startRow ?? 1, "startRow", 1);
  const endRow = wpsConnectorInteger(input.endRow ?? size.rowCount, "endRow", 1);
  if (!columns.length || columns.some((column) => column > size.columnCount) || endRow < startRow || endRow > size.rowCount) wpsConnectorFail("INVALID_ARGUMENT", "Table column format target is outside table bounds.", { columns, startRow, endRow, ...size });
  const targets = [];
  for (let row = startRow; row <= endRow; row += 1) for (const column of columns) targets.push({ row, column });
  return { ...wpsConnectorWppFormatTableCells(table, tableIndex, targets, input.format || {}, input), columns, affectedRange: { columns, startRow, endRow } };
}
const WPS_CONNECTOR_WPP_CELL_FORMAT_FIELD_GROUPS = {
  font: ["font.name", "font.nameFarEast", "font.nameAscii", "font.size", "font.bold", "font.italic", "font.underline", "font.color", "font.highlightColor"],
  paragraph: ["paragraph.alignment", "paragraph.spaceBefore", "paragraph.spaceAfter", "paragraph.lineSpacing", "paragraph.lineSpacingRule", "paragraph.leftIndent", "paragraph.firstLineIndent", "paragraph.rightIndent", "paragraph.wordWrap", "paragraph.keepWithNext", "paragraph.keepTogether", "paragraph.pageBreakBefore"],
  shading: ["shading.backgroundColor", "shading.foregroundColor", "shading.texture"],
  borders: ["borders.enable", "borders.top.lineStyle", "borders.top.lineWidth", "borders.top.color", "borders.left.lineStyle", "borders.left.lineWidth", "borders.left.color", "borders.bottom.lineStyle", "borders.bottom.lineWidth", "borders.bottom.color", "borders.right.lineStyle", "borders.right.lineWidth", "borders.right.color"],
  padding: ["padding.top", "padding.bottom", "padding.left", "padding.right"],
  cell: ["width", "height", "verticalAlignment", "padding.top", "padding.bottom", "padding.left", "padding.right"],
};
WPS_CONNECTOR_WPP_CELL_FORMAT_FIELD_GROUPS.cells = WPS_CONNECTOR_WPP_CELL_FORMAT_FIELD_GROUPS.cell;
const WPS_CONNECTOR_WPP_CELL_FORMAT_KNOWN_FIELDS = new Set([
  "width", "height", "verticalAlignment", "cells.verticalAlignment",
  "padding.top", "padding.bottom", "padding.left", "padding.right",
  "cells.padding.top", "cells.padding.bottom", "cells.padding.left", "cells.padding.right",
  "font.name", "font.nameFarEast", "font.nameAscii", "font.size", "font.bold", "font.italic", "font.underline", "font.color", "font.highlightColor",
  "paragraph.alignment", "paragraph.spaceBefore", "paragraph.spaceAfter", "paragraph.lineSpacing", "paragraph.lineSpacingRule", "paragraph.leftIndent", "paragraph.firstLineIndent", "paragraph.rightIndent", "paragraph.wordWrap", "paragraph.keepWithNext", "paragraph.keepTogether", "paragraph.pageBreakBefore",
  "shading.backgroundColor", "shading.foregroundColor", "shading.texture",
]);
// wpp.read_table_format_sample / read_table_format_range take `fields` as dotted paths,
// but callers also pass group names ("font", "borders", "padding"). A group name matched no
// branch and the sample came back as { row, column } only. Expand groups to their members
// and report names that match nothing instead of dropping them silently.
function wpsConnectorWppExpandCellFormatFields(fields = []) {
  const list = Array.isArray(fields) ? fields : [];
  const expanded = [];
  const unknownFields = [];
  const push = (field) => { if (!expanded.includes(field)) expanded.push(field); };
  for (const raw of list) {
    const field = typeof raw === "string" ? raw.trim() : "";
    if (!field) { if (raw !== undefined && raw !== null && String(raw) !== "") unknownFields.push(String(raw)); continue; }
    const group = WPS_CONNECTOR_WPP_CELL_FORMAT_FIELD_GROUPS[field];
    if (group) { for (const member of group) push(member); continue; }
    if (WPS_CONNECTOR_WPP_CELL_FORMAT_KNOWN_FIELDS.has(field) || field.startsWith("borders.")) { push(field); continue; }
    unknownFields.push(field);
  }
  return { fields: expanded, unknownFields };
}
function wpsConnectorWppCellFormatFields(cell, row, column, fields = []) {
  if (!Array.isArray(fields) || !fields.length) return wpsConnectorWppCellFormat(cell, row, column);
  const expandedFields = wpsConnectorWppExpandCellFormatFields(fields).fields;
  const want = new Set(expandedFields);
  const has = (field) => want.has(field);
  const range = wpsConnectorSafeGet(cell, "Range");
  const out = { row, column };
  if (has("width")) out.width = wpsConnectorSafeGet(cell, "Width");
  if (has("height")) out.height = wpsConnectorSafeGet(cell, "Height");
  if (has("verticalAlignment") || has("cells.verticalAlignment")) out.verticalAlignment = wpsConnectorSafeGet(cell, "VerticalAlignment");
  const padding = {};
  for (const key of ["top", "bottom", "left", "right"]) if (has(`padding.${key}`) || has(`cells.padding.${key}`)) padding[key] = wpsConnectorSafeGet(cell, `${key[0].toUpperCase()}${key.slice(1)}Padding`);
  if (Object.keys(padding).length) out.padding = padding;
  const fontFields = expandedFields.filter((field) => field.startsWith("font."));
  if (fontFields.length) {
    const font = wpsConnectorSafeGet(range, "Font");
    const next = {};
    if (has("font.name")) next.name = wpsConnectorWppFontName(font);
    if (has("font.nameFarEast")) next.nameFarEast = wpsConnectorSafeGet(font, "NameFarEast");
    if (has("font.nameAscii")) next.nameAscii = wpsConnectorSafeGet(font, "NameAscii");
    if (has("font.size")) next.size = wpsConnectorSafeGet(font, "Size");
    if (has("font.bold")) next.bold = wpsConnectorBoolFormat(wpsConnectorSafeGet(font, "Bold"));
    if (has("font.italic")) next.italic = wpsConnectorBoolFormat(wpsConnectorSafeGet(font, "Italic"));
    if (has("font.underline")) next.underline = wpsConnectorUnderlineFormat(wpsConnectorSafeGet(font, "Underline"));
    if (has("font.color")) next.color = wpsConnectorWppColorText(wpsConnectorSafeGet(font, "Color"));
    if (has("font.highlightColor")) next.highlightColor = wpsConnectorWppColorText(wpsConnectorSafeGet(font, "HighlightColor"));
    out.font = next;
  }
  const paragraphFields = expandedFields.filter((field) => field.startsWith("paragraph."));
  if (paragraphFields.length) {
    const paragraph = wpsConnectorSafeGet(range, "ParagraphFormat");
    const next = {};
    for (const [field, property] of [["alignment", "Alignment"], ["spaceBefore", "SpaceBefore"], ["spaceAfter", "SpaceAfter"], ["lineSpacing", "LineSpacing"], ["lineSpacingRule", "LineSpacingRule"], ["leftIndent", "LeftIndent"], ["firstLineIndent", "FirstLineIndent"], ["rightIndent", "RightIndent"]]) if (has(`paragraph.${field}`)) next[field] = wpsConnectorSafeGet(paragraph, property);
    for (const [field, property] of [["wordWrap", "WordWrap"], ["keepWithNext", "KeepWithNext"], ["keepTogether", "KeepTogether"], ["pageBreakBefore", "PageBreakBefore"]]) if (has(`paragraph.${field}`)) next[field] = wpsConnectorBoolFormat(wpsConnectorSafeGet(paragraph, property));
    out.paragraph = next;
  }
  const shadingFields = expandedFields.filter((field) => field.startsWith("shading."));
  if (shadingFields.length) {
    const shading = wpsConnectorSafeGet(range, "Shading");
    const next = {};
    if (has("shading.backgroundColor")) next.backgroundColor = wpsConnectorWppColorText(wpsConnectorSafeGet(shading, "BackgroundPatternColor"));
    if (has("shading.foregroundColor")) next.foregroundColor = wpsConnectorWppColorText(wpsConnectorSafeGet(shading, "ForegroundPatternColor"));
    if (has("shading.texture")) next.texture = wpsConnectorSafeGet(shading, "Texture");
    out.shading = next;
  }
  const borderFields = expandedFields.filter((field) => field.startsWith("borders."));
  if (borderFields.length) {
    const borders = wpsConnectorSafeGet(cell, "Borders");
    out.borders = has("borders.enable") && borderFields.length === 1 ? { enable: wpsConnectorBoolFormat(wpsConnectorSafeGet(borders, "Enable")) } : wpsConnectorBorderFormat(borders);
  }
  return out;
}
function wpsConnectorWppCellStyleSample(cell, row, column, fields) {
  const requested = Array.isArray(fields) && fields.length ? fields : [];
  const expanded = wpsConnectorWppExpandCellFormatFields(requested);
  return { row, column, format: wpsConnectorWppCellFormatFields(cell, row, column, requested), unknownFields: expanded.unknownFields };
}
function wpsConnectorWppReadTableFormatSample(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const started = Date.now();
  const cells = Array.isArray(input.cells) ? input.cells : [];
  if (!cells.length) wpsConnectorFail("INVALID_ARGUMENT", "cells is required.", { field: "cells" });
  const requested = Array.isArray(input.fields) ? input.fields : [];
  const expanded = wpsConnectorWppExpandCellFormatFields(requested);
  if (requested.length && !expanded.fields.length) wpsConnectorFail("INVALID_ARGUMENT", "fields must name at least one readable cell format field or group.", { field: "fields", unknownFields: expanded.unknownFields });
  const results = cells.map((item) => {
    const row = wpsConnectorInteger(item.row, "cells[].row", 1);
    const column = wpsConnectorInteger(item.col ?? item.column, "cells[].col", 1);
    wpsConnectorWppAssertCell(table, row, column);
    return wpsConnectorWppCellStyleSample(table.Cell(row, column), row, column, requested);
  });
  return { host: "wpp", tableIndex, count: results.length, fields: requested, resolvedFields: expanded.fields, unknownFields: expanded.unknownFields, cells: results, durationMs: Date.now() - started };
}
function wpsConnectorWppFormatReadPath(object, path) { return String(path).split(".").reduce((value, key) => value == null ? undefined : value[key], object); }
function wpsConnectorWppFormatComparable(path, value) {
  if (/color/i.test(path)) return wpsConnectorWppColorText(value);
  if (path === "paragraph.alignment") return wpsConnectorWppAlignmentComparable(value);
  if (path === "verticalAlignment") return wpsConnectorWppVerticalAlignmentComparable(value);
  if (/borders\.(?:type|lineStyle)$/.test(path)) return wpsConnectorWppBorderLineStyleComparable(value);
  if (/borders\.(?:width|lineWidth)$/.test(path)) return wpsConnectorWppBorderLineWidthComparable(value);
  if (["font.bold", "font.italic", "font.underline", "paragraph.wordWrap", "borders.enable"].includes(path)) {
    if (value === true || value === false) return value;
    const text = String(value ?? "").trim().toLowerCase();
    if (text === "true" || text === "-1" || text === "1") return true;
    if (text === "false" || text === "0") return false;
  }
  const numeric = Number(value);
  if (Number.isFinite(numeric) && String(value ?? "").trim() !== "") return numeric;
  return String(value ?? "").trim();
}
function wpsConnectorWppFormatReadbackMismatches(expectedCells = [], actualCells = []) {
  const actualByKey = new Map(actualCells.map((cell) => [`${cell.row}:${cell.column}`, cell.format || cell]));
  const fields = ["font.name", "font.nameFarEast", "font.nameAscii", "font.size", "font.bold", "font.italic", "font.underline", "font.color", "paragraph.alignment", "paragraph.wordWrap", "paragraph.leftIndent", "paragraph.firstLineIndent", "paragraph.rightIndent", "shading.backgroundColor", "borders.enable", "verticalAlignment"];
  const mismatches = [];
  for (const expectedCell of expectedCells) {
    expectedCell = { row: expectedCell.row, column: expectedCell.column, ...wpsConnectorWppNormalizeCellFormat(expectedCell).format };
    const actual = actualByKey.get(`${expectedCell.row}:${expectedCell.column}`);
    if (!actual) { mismatches.push({ row: expectedCell.row, column: expectedCell.column, field: "cell", expected: "present", actual: "missing" }); continue; }
    for (const field of fields) {
      const expected = wpsConnectorWppFormatReadPath(expectedCell, field);
      if (expected === undefined) continue;
      const received = wpsConnectorWppFormatReadPath(actual, field);
      if (wpsConnectorWppFormatComparable(field, expected) !== wpsConnectorWppFormatComparable(field, received)) mismatches.push({ row: expectedCell.row, column: expectedCell.column, field, expected, actual: received });
    }
  }
  return mismatches;
}
function wpsConnectorWppReadTableFormatRange(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const started = Date.now();
  const bounds = wpsConnectorWppTableBounds(input, table);
  const cells = [];
  const requested = Array.isArray(input.fields) ? input.fields : [];
  const expanded = wpsConnectorWppExpandCellFormatFields(requested);
  if (requested.length && !expanded.fields.length) wpsConnectorFail("INVALID_ARGUMENT", "fields must name at least one readable cell format field or group.", { field: "fields", unknownFields: expanded.unknownFields });
  for (let row = bounds.startRow; row <= bounds.endRow; row += 1) for (let column = bounds.startCol; column <= bounds.endCol; column += 1) {
    try { cells.push(wpsConnectorWppCellStyleSample(table.Cell(row, column), row, column, requested)); } catch {}
  }
  return { host: "wpp", tableIndex, count: cells.length, fields: requested, resolvedFields: expanded.fields, unknownFields: expanded.unknownFields, affectedRange: { startRow: bounds.startRow, endRow: bounds.endRow, startCol: bounds.startCol, endCol: bounds.endCol }, cells, durationMs: Date.now() - started };
}
function wpsConnectorWppReadTableStructure(input = {}) {
  const { table, tableIndex } = wpsConnectorWppTable(input);
  const size = wpsConnectorWppTableSize(table);
  const out = { host: "wpp", tableIndex, ...size };
  if (input.includeMergedCells !== false) {const merged=wpsConnectorWppReadMergedCells({tableIndex});out.mergedCells=merged.mergedCells;out.mergedCellsCoverage={complete:merged.complete,verified:merged.verified,readMethod:merged.readMethod,warnings:merged.warnings};}
  if (input.includeRowHeights) out.rowHeights = wpsConnectorWppReadRowHeights({ tableIndex }).rowHeights;
  if (input.includeColumnWidths) out.columnWidths = wpsConnectorWppReadColumnWidths({ tableIndex }).columnWidths;
  return out;
}
function wpsConnectorWppReadTableCellStyles(input = {}) {
  if (Array.isArray(input.cells) && input.cells.length) return wpsConnectorWppReadTableFormatSample(input);
  return wpsConnectorWppReadTableFormatRange(input);
}
function wpsConnectorWppFilterTableFormat(format, scope) {
  const rawScopes = Array.isArray(scope) ? scope : [scope || "style_safe"];
  const scopes = new Set(rawScopes.flatMap((item) => String(item).split(/[,+]/)).map((item) => item.trim()).filter(Boolean));
  if (scopes.has("all")) return format;
  if (scopes.has("style_safe")) ["border", "font", "headerShading", "alignment"].forEach((item) => scopes.add(item));
  const out = { rowCount: format.rowCount, columnCount: format.columnCount };
  if (scopes.has("table_only")) out.table = format.table;
  if (scopes.has("row_height")) out.rowHeights = format.rowHeights;
  if (scopes.has("col_width")) out.columnWidths = format.columnWidths;
  if (scopes.has("merged_cells")) out.mergedCells = format.mergedCells;
  const table = {};
  if (scopes.has("border")) table.borders = format.table?.borders;
  if (scopes.has("alignment")) table.alignment = format.table?.alignment;
  if (Object.keys(table).length) out.table = { ...(out.table || {}), ...table };
  const cellScopes = new Set(["cell_style", "border", "font", "headerShading", "alignment"]);
  if ([...scopes].some((item) => cellScopes.has(item))) {
    out.cells = (format.cells || []).map((cell) => {
      if (scopes.has("cell_style")) return cell;
      const next = { row: cell.row, column: cell.column };
      if (scopes.has("border")) next.borders = cell.borders;
      if (scopes.has("font")) next.font = cell.font;
      if (scopes.has("alignment")) { next.paragraph = cell.paragraph; next.verticalAlignment = cell.verticalAlignment; }
      if (scopes.has("headerShading") && cell.row === 1) { next.shading = cell.shading; next.font = { ...(next.font || {}), bold: cell.font?.bold }; }
      return next;
    });
  }
  return out;
}
function wpsConnectorWppCopyTableStyle(input = {}) {
  const sourceTableIndex = wpsConnectorInteger(input.sourceTableIndex, "sourceTableIndex", 1);
  const targetTableIndex = wpsConnectorInteger(input.targetTableIndex, "targetTableIndex", 1);
  const scope = input.scope || ["border", "font", "headerShading", "alignment"];
  const source = wpsConnectorWppReadTableFormat({ tableIndex: sourceTableIndex }).format;
  const filtered = wpsConnectorWppFilterTableFormat(source, scope);
  const result = wpsConnectorWppApplyTableFormat({ tableIndex: targetTableIndex, format: filtered });
  return { host: "wpp", copied: true, sourceTableIndex, targetTableIndex, scope, applied: result.applied, layoutCopied: Boolean(filtered.columnWidths || filtered.rowHeights || filtered.mergedCells) };
}
function wpsConnectorWppDuplicateTableAppearance(input = {}) { return { ...wpsConnectorWppCopyTableStyle({ sourceTableIndex: input.sourceTableIndex, targetTableIndex: input.targetTableIndex, scope: "all" }), duplicatedAppearance: true, keepContent: input.keepContent !== false }; }

function wpsConnectorPositiveNumber(value, field) {
  const n = Number(value);
  if (!Number.isFinite(n) || n <= 0) wpsConnectorFail("INVALID_ARGUMENT", `${field} must be a positive number.`, { field, value });
  return n;
}
function wpsConnectorWppInsertTableWithLayout(input = {}) {
  const result = wpsConnectorWppInsertTable(input);
  const tableIndex = result.tableIndex;
  const applied = [];
  if (!tableIndex) return { ...result, layoutApplied: false, warnings: [{ code: "TABLE_INDEX_UNAVAILABLE" }] };
  const reset = wpsConnectorWppResetTableLayout({ tableIndex, fitToPageWidth: input.fitToPageWidth !== false, preferredWidthPercent: input.preferredWidthPercent || 100, horizontalText: input.horizontalText !== false, rowHeightRule: input.rowHeightRule || "auto", cellPadding: input.cellPadding });
  applied.push(...reset.applied);
  const fmt = wpsConnectorWppFormatTable({ tableIndex, border: input.border !== false, alignment: input.alignment || "center", headerRowBold: input.headerRowBold !== false, fontName: input.fontName, fontSize: input.fontSize });
  applied.push(...fmt.applied);
  const widths = wpsConnectorWppBuildColumnWidths(result.columnCount, input);
  const widthResult = widths.length ? wpsConnectorWppSetColumnWidths({ tableIndex, columnWidths: widths, disableAutoFit: input.disableAutoFitForWidths !== false, tolerance: input.widthTolerance }) : null;
  const readback = wpsConnectorWppReadTableFormat({ tableIndex });
  return { ...result, insertedTableWithLayout: true, layoutApplied: true, applied, widthResult, warnings: [...(reset.warnings || []), ...(widthResult?.warnings || [])], formatSummary: { rowHeights: readback.format.rowHeights, columnWidths: readback.format.columnWidths } };
}
function wpsConnectorWppImageSource(input = {}) {
  const source = String(input.path || input.url || "").trim();
  if (!source) wpsConnectorFail("INVALID_ARGUMENT", "path or url is required.", { fields: ["path", "url"] });
  return source;
}
function wpsConnectorWppImageCollectionCount(collection) {
  try { return Number(wpsConnectorMember(collection, "Count") || 0); } catch { return 0; }
}
function wpsConnectorWppImageCollections() {
  const document = wpsConnectorApp().ActiveDocument;
  const items = [];
  if (document?.InlineShapes) items.push({ collectionType: "inline", sourceType: "InlineShapes", collection: document.InlineShapes });
  if (document?.Shapes) items.push({ collectionType: "shape", sourceType: "Shapes", collection: document.Shapes });
  if (!items.length) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer image collections are not available.");
  return items.map((item) => ({ ...item, count: wpsConnectorWppImageCollectionCount(item.collection) }));
}
function wpsConnectorWppImageTotal() {
  return wpsConnectorWppImageCollections().reduce((sum, item) => sum + item.count, 0);
}
function wpsConnectorWppImageItem(shape, index, meta = {}) {
  return {
    index,
    collectionType: meta.collectionType || "",
    sourceType: meta.sourceType || "",
    collectionIndex: meta.collectionIndex,
    imageId: String(wpsConnectorMember(shape, "ID") || index),
    width: Number(wpsConnectorMember(shape, "Width") || 0) || undefined,
    height: Number(wpsConnectorMember(shape, "Height") || 0) || undefined,
    lockAspectRatio: wpsConnectorMember(shape, "LockAspectRatio"),
    source: String(wpsConnectorMember(shape?.LinkFormat, "SourceFullName") || wpsConnectorMember(shape, "Name") || ""),
  };
}
function wpsConnectorWppReadImages() {
  const collections = wpsConnectorWppImageCollections();
  const images = [];
  let index = 1;
  for (const item of collections) {
    for (let i = 1; i <= item.count; i += 1) {
      try {
        images.push(wpsConnectorWppImageItem(item.collection.Item(i), index, { collectionType: item.collectionType, sourceType: item.sourceType, collectionIndex: i }));
        index += 1;
      } catch {}
    }
  }
  return { host: "wpp", count: images.length, imageCount: images.length, collections: collections.map(({ collectionType, sourceType, count }) => ({ collectionType, sourceType, count })), images };
}
function wpsConnectorWppFindImage(input = {}) {
  const collections = wpsConnectorWppImageCollections();
  const count = collections.reduce((sum, item) => sum + item.count, 0);
  const imageIndex = input.imageIndex === undefined ? count : wpsConnectorInteger(input.imageIndex, "imageIndex", 1);
  if (imageIndex < 1 || imageIndex > count) wpsConnectorFail("IMAGE_NOT_FOUND", `Image not found: ${imageIndex}`, { imageIndex, imageCount: count });
  let cursor = 1;
  for (const item of collections) {
    for (let i = 1; i <= item.count; i += 1) {
      if (cursor === imageIndex) return { shape: item.collection.Item(i), imageIndex, imageCount: count, collectionType: item.collectionType, sourceType: item.sourceType, collectionIndex: i };
      cursor += 1;
    }
  }
  wpsConnectorFail("IMAGE_NOT_FOUND", `Image not found: ${imageIndex}`, { imageIndex, imageCount: count });
}
function wpsConnectorWppApplyImageFormat(shape, input = {}) {
  const applied = [];
  if (typeof input.lockAspectRatio === "boolean") { try { shape.LockAspectRatio = input.lockAspectRatio ? -1 : 0; applied.push("lockAspectRatio"); } catch {} }
  if (input.width !== undefined) { shape.Width = wpsConnectorPositiveNumber(input.width, "width"); applied.push("width"); }
  if (input.height !== undefined) { shape.Height = wpsConnectorPositiveNumber(input.height, "height"); applied.push("height"); }
  return applied;
}
function wpsConnectorWppStrictInlineImages(doc){
  const collection=doc.InlineShapes,rawCount=wpsConnectorMember(collection,"Count"),count=Number(rawCount);
  if(!collection||rawCount===undefined||rawCount===null||rawCount===""||!Number.isInteger(count)||count<0||count>100)wpsConnectorFail("PLAN_IMAGE_VERIFY_UNAVAILABLE","Native inline-picture collection unavailable or exceeds readback limit.");
  const images=[];
  for(let index=1;index<=count;index++){
    const shape=collection.Item(index),range=shape?.Range,width=wpsConnectorMember(shape,"Width"),height=wpsConnectorMember(shape,"Height"),rawType=wpsConnectorMember(shape,"Type"),type=Number(rawType),start=Number(wpsConnectorMember(range,"Start")),end=Number(wpsConnectorMember(range,"End"));
    if(!shape||!range||rawType===undefined||rawType===null||rawType===""||!Number.isInteger(type)||type<1||typeof width!=="number"||typeof height!=="number"||!Number.isFinite(width)||!Number.isFinite(height)||width<=0||height<=0||!Number.isInteger(start)||!Number.isInteger(end)||end<=start)wpsConnectorFail("PLAN_IMAGE_VERIFY_UNAVAILABLE","Inline image dimensions or native range unavailable.",{index});
    const a=wpsConnectorSafeGet(shape,"LockAspectRatio"),lockAspectRatio=a===true||a===1||a===-1?true:a===false||a===0?false:null;
    images.push({index,type,start,end,width,height,lockAspectRatio});
  }return {collection,images};
}
function wpsConnectorWppReadImagesVerified(){
  const {images}=wpsConnectorWppStrictInlineImages(wpsConnectorApp().ActiveDocument);
  const pictures=images.filter(x=>x.type===3||x.type===4);return {host:"wpp",indexBase:1,images:pictures,scope:"inlinePicturesOnly",verification:{ok:true,status:"passed",count:pictures.length,inlineObjectsScanned:images.length}};
}
function wpsConnectorWppSetStrictImageDimensions(shape,format){
  if(format.lockAspectRatio!==undefined)shape.LockAspectRatio=format.lockAspectRatio?-1:0;
  if(format.width!==undefined)shape.Width=format.width;
  if(format.height!==undefined)shape.Height=format.height;
}
// Native WPS FileSystem staging uses only server-validated supplied image bytes. The
// native path never comes from the external caller; exactly one AddPicture route runs.
const wpsConnectorHostImageMaterials=new Map();
function wpsConnectorImageFsExists(fs,path){
  const method=typeof fs.Exists==="function"?"Exists":typeof fs.existsSync==="function"?"existsSync":null;
  if(!method)throw Error("Native FileSystem existence read unavailable.");const value=fs[method](path);if(value===true||value===-1||value===1)return true;if(value===false||value===0)return false;throw Error("Native FileSystem existence result unreadable.");
}
function wpsConnectorImageServerPathDiagnostic(input){
  const out={nativeFileSystemAvailable:false,nativeSourceExists:null,nativeSourceReadBytes:null,nativeSourceLengthMatches:null};
  try{const fs=wpsConnectorMember(wpsConnectorApp(),"FileSystem");if(!fs)return out;out.nativeFileSystemAvailable=true;
    out.nativeSourceExists=wpsConnectorImageFsExists(fs,input.materialPath);
    const expected=input.materialMeta?.byteLength;if(out.nativeSourceExists&&Number.isInteger(expected)&&expected>0&&expected<=2*1024*1024&&typeof fs.readAsBinaryString==="function"){
      const raw=fs.readAsBinaryString(input.materialPath);if(typeof raw==="string"){out.nativeSourceReadBytes=raw.length;out.nativeSourceLengthMatches=raw.length===expected;}
    }
  }catch{out.nativeFileSystemDiagnosticIncomplete=true;}return out;
}
function wpsConnectorWppHostImageStage(input){
  const limit=2*1024*1024,meta=input.materialMeta,base64=input.imageBase64;
  if(typeof base64!=="string"||!base64.length||base64.length>Math.ceil(limit/3)*4||!(/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/).test(base64)||!Number.isInteger(meta?.byteLength)||meta.byteLength<1||meta.byteLength>limit||!["png","jpg"].includes(meta.format)||typeof atob!=="function"||typeof btoa!=="function")wpsConnectorFail("PLAN_IMAGE_MATERIAL_INVALID","Host staging requires canonical server-validated bounded image bytes and native byte decoding.",{possiblyApplied:false});
  let bytes;try{bytes=atob(base64);if(bytes.length!==meta.byteLength||btoa(bytes)!==base64||meta.format==="png"&&!bytes.startsWith("\x89PNG\r\n\x1a\n")||meta.format==="jpg"&&(!bytes.startsWith("\xff\xd8")||!bytes.endsWith("\xff\xd9")))throw Error();}catch{wpsConnectorFail("PLAN_IMAGE_MATERIAL_INVALID","Host staging byte decode differs from validated material metadata.",{possiblyApplied:false});}
  const fs=wpsConnectorMember(wpsConnectorApp(),"FileSystem"),methods=["tmpdir","mkdtempSync","writeAsBinaryString","readAsBinaryString","unlinkSync","rmdirSync"];
  if(!fs||methods.some(k=>typeof fs[k]!=="function")||typeof fs.Exists!=="function"&&typeof fs.existsSync!=="function")wpsConnectorFail("PLAN_IMAGE_VERIFY_UNAVAILABLE","Native WPS FileSystem temporary staging/readback/cleanup APIs unavailable; no document write.",{possiblyApplied:false});
  if(wpsConnectorHostImageMaterials.size>=32)wpsConnectorFail("PLAN_IMAGE_VERIFY_UNAVAILABLE","Native temporary material capacity reached; inspect unresolved image operations first.",{possiblyApplied:false});
  const id=meta.hostStageId;if(typeof id!=="string"||!(/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i).test(id)||wpsConnectorHostImageMaterials.has(id))wpsConnectorFail("PLAN_IMAGE_VERIFY_UNAVAILABLE","Server-generated unique native staging identity unavailable or already retained; no write.",{possiblyApplied:false});
  let root;try{root=fs.tmpdir();}catch{}
  if(typeof root!=="string"||!(/^(?:\/[^\x00-\x1f]*|[A-Za-z]:[\\/][^\x00-\x1f]*)$/).test(root)||/(?:^|[\\/])\.{1,2}(?:$|[\\/])/.test(root)||root==="/"||/^[/\\]{2}/.test(root))wpsConnectorFail("PLAN_IMAGE_VERIFY_UNAVAILABLE","Native temporary directory path unavailable or unsafe; no document write.",{possiblyApplied:false});
  const sep=/^[A-Za-z]:/.test(root)?"\\":"/",prefix=root.replace(/[\\/]+$/,"")+sep+"connector-suite-host-img-"+id;
  let directory=null,path=null,creationBegan=false,unexpectedFile=false,byteDiagnostic={expectedByteLength:bytes.length,expectedSha256:meta.sha256};
  const cleanup=()=>{
    if(!directory||unexpectedFile)return false;
    try{if(path&&wpsConnectorImageFsExists(fs,path))fs.unlinkSync(path);if(path&&wpsConnectorImageFsExists(fs,path))return false;
      if(wpsConnectorImageFsExists(fs,directory)){if(typeof fs.readdirSync!=="function")return false;const entries=fs.readdirSync(directory);if(!Array.isArray(entries)||entries.length!==0)return false;fs.rmdirSync(directory);}if(wpsConnectorImageFsExists(fs,directory))return false;
      wpsConnectorHostImageMaterials.delete(id);return true;
    }catch{return false;}
  };
  try{
    if(wpsConnectorImageFsExists(fs,prefix))throw Error("Native unique staging prefix already exists.");
    creationBegan=true;const made=fs.mkdtempSync(prefix);
    // Some implementations follow Node's prefix+random return, others create
    // the exact path and return void. Only a newly created exact direct child
    // of the native temp root is accepted; no guessed path or traversal.
    if(typeof made==="string"&&made.startsWith(prefix)&&/^[A-Za-z0-9_-]{0,32}$/.test(made.slice(prefix.length))&&wpsConnectorImageFsExists(fs,made))directory=made;
    else if((made===undefined||made===null||made===true||made===1||made===-1)&&wpsConnectorImageFsExists(fs,prefix))directory=prefix;
    else throw Error("Native temporary directory creation result could not be proven.");
    wpsConnectorHostImageMaterials.set(id,{directory,path:null});const candidate=directory+sep+"material."+meta.format;
    if(wpsConnectorImageFsExists(fs,candidate)){unexpectedFile=true;throw Error("Native staged file unexpectedly exists.");}path=candidate;
    wpsConnectorHostImageMaterials.set(id,{directory,path});const written=fs.writeAsBinaryString(path,bytes);
    byteDiagnostic.nativeWriteResultType=written===null?"null":typeof written;if(typeof written==="boolean"||typeof written==="number"&&Number.isFinite(written))byteDiagnostic.nativeWriteResult=written;
    const actual=fs.readAsBinaryString(path);byteDiagnostic.nativeReadResultType=actual===null?"null":Array.isArray(actual)?"array":ArrayBuffer.isView(actual)?"typedArray":actual instanceof ArrayBuffer?"arrayBuffer":typeof actual;
    byteDiagnostic.nativeStagedFileExists=wpsConnectorImageFsExists(fs,path);
    // Real Mac WPS build20 readAsBinaryString returns signed-byte extensions
    // (PNG 0x89 -> UTF-16 0xff89), not a raw 8-bit JS string. Accept only
    // exact expected bytes OR their exact signed-eight-bit extension. Never
    // mask arbitrary high bits or decode unknown encodings.
    let stringBytesMatch=false,signedExtensionCount=0,firstSignedExtensionIndex=null;
    if(typeof actual==="string"||Array.isArray(actual)||ArrayBuffer.isView(actual)||actual instanceof ArrayBuffer){const array=actual instanceof ArrayBuffer?new Uint8Array(actual):actual,n=typeof array==="string"||Array.isArray(array)?array.length:array.length??array.byteLength;byteDiagnostic.nativeReadLength=Number.isInteger(n)?n:null;
      if(Number.isInteger(n)){const unit=i=>typeof array==="string"?array.charCodeAt(i):Number.isInteger(array[i])?array[i]:null;let mismatch=0,compareLimit=Math.min(bytes.length,n);
        while(mismatch<compareLimit){const expected=bytes.charCodeAt(mismatch),read=unit(mismatch);if(read===expected){mismatch++;continue;}
          if(typeof actual==="string"&&expected>=0x80&&read===(0xff00|expected)){if(firstSignedExtensionIndex===null)firstSignedExtensionIndex=mismatch;signedExtensionCount++;mismatch++;continue;}break;}
        if(mismatch<compareLimit||n!==bytes.length)byteDiagnostic.firstMismatch={index:mismatch,expectedCodeUnit:mismatch<bytes.length?bytes.charCodeAt(mismatch):null,actualCodeUnit:mismatch<n?unit(mismatch):null};
        stringBytesMatch=typeof actual==="string"&&n===bytes.length&&mismatch===n;
      }}
    byteDiagnostic.nativeSignedExtensionCount=signedExtensionCount;byteDiagnostic.firstSignedExtensionIndex=firstSignedExtensionIndex;
    if(!byteDiagnostic.nativeStagedFileExists||!stringBytesMatch)throw Error("Native staged image bytes do not exactly match.");
    return {source:path,id,cleanup,proof:{nativeHostTemp:true,hostTempByteLength:actual.length,hostTempBytesMatch:true,nativeReadEncoding:signedExtensionCount?"signed8BitExtension":"exact8Bit",nativeSignedExtensionCount:signedExtensionCount,firstSignedExtensionIndex,hostTempMaterialId:id,hostTempDirectoryModeVerified:false}};
  }catch(e){
    const cleaned=directory?cleanup():!creationBegan;if(!cleaned&&creationBegan&&!wpsConnectorHostImageMaterials.has(id))wpsConnectorHostImageMaterials.set(id,{directory,path,unprovenDirectory:true});
    wpsConnectorFail("PLAN_IMAGE_VERIFY_UNAVAILABLE","Native temporary image staging or exact byte readback failed; no document write.",{reason:["Native unique staging prefix already exists.","Native temporary directory creation result could not be proven.","Native staged file unexpectedly exists.","Native staged image bytes do not exactly match."].includes(e.message)?e.message:"native_filesystem_error",possiblyApplied:false,hostTempMaterialId:id,hostTempCleanup:cleaned?"cleaned_or_not_created":"retained_unproven",byteDiagnostic});
  }
}
function wpsConnectorWppInsertImageVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,format=core.verifiedImageDimensions(input);
  const presentation=input.materialPresentation??"nativePath",hostTemp=presentation==="hostTemp";
  if(input.location!=="DocumentEnd"||input.operationScope?.mode==="selection"||!["nativePath","fileUri","hostTemp"].includes(presentation)||hostTemp&&(input.materialPath!==undefined||typeof input.imageBase64!=="string")||!hostTemp&&(typeof input.materialPath!=="string"||!/[\/\\]connector-suite-img-[^/\\]+[\/\\][0-9a-f-]+\.(png|jpg)$/i.test(input.materialPath)||input.imageBase64!==undefined)||!/^[a-f0-9]{64}$/.test(input.materialMeta?.sha256||""))wpsConnectorFail("PLAN_IMAGE_MATERIAL_INVALID","Verified insertion requires server-validated image bytes and DocumentEnd. No arbitrary path/URL.",{possiblyApplied:false});
  if(input.diagnosticOnly!==undefined){
    if(input.diagnosticOnly!==true||!hostTemp)wpsConnectorFail("PLAN_IMAGE_MATERIAL_INVALID","diagnosticOnly:true requires explicit hostTemp; no document write.",{possiblyApplied:false});
    if(input.__wpsConnectorTarget?.documentKey&&wpsConnectorScope().documentKey!==input.__wpsConnectorTarget.documentKey)wpsConnectorFail("PLAN_IMAGE_VERIFY_UNAVAILABLE","Bound document identity changed; no document write.",{possiblyApplied:false});
    const stage=wpsConnectorWppHostImageStage(input),cleaned=stage.cleanup();
    return {host:"wpp",diagnosticOnly:true,inserted:false,status:cleaned?"completed":"stopped",blocksOk:cleaned,verification:{ok:cleaned,status:cleaned?"passed":"mismatch",documentWritten:false,nativeHostTempBytesMatch:true,embedded:false},diagnostics:{...stage.proof,hostTempCleanup:cleaned?"cleaned":"cleanup_unverified"},timings:{totalMs:Date.now()-began},...(!cleaned?{failure:{code:"IMAGE_MATERIAL_CLEANUP_UNVERIFIED",possiblyApplied:false,replay:false}}:{})};
  }
  const rev=wpsConnectorWppRevisionState();if(rev.trackChangesState||rev.revisionCount!==0)wpsConnectorFail("PLAN_IMAGE_VERIFY_UNAVAILABLE","Verified image insertion requires no tracked changes.");
  const before=wpsConnectorWppStrictDocumentSnapshot(),doc=before.model.document,old=wpsConnectorWppStrictInlineImages(doc);
  const start=before.model.contentStart,end=Number(wpsConnectorMember(before.model.content,"End"));
  const refuse=(reason,details={})=>wpsConnectorFail("PLAN_IMAGE_VERIFY_UNAVAILABLE","Native document-end image insertion unavailable; no write.",{reason,contentLength:before.raw.length,nativeStart:start,nativeEnd:end,tableCount:before.bounds.length,possiblyApplied:false,...details});
  if(!Number.isInteger(start)||!Number.isInteger(end)||end<=start||typeof doc.Range!=="function")refuse("native_document_bounds");
  let at=null,target=null;
  // Prefer the last paragraph mark. If the host's table range includes that
  // mark, use only an exact native collapse at document End, never inside it.
  for(const candidate of [end-1,end]){
    if(before.bounds.some(([a,b])=>candidate>=a&&candidate<b))continue;
    try{const r=doc.Range(candidate,candidate);if(Number(wpsConnectorMember(r,"Start"))===candidate&&Number(wpsConnectorMember(r,"End"))===candidate){at=candidate;target=r;break;}}catch{}
  }
  if(!target)refuse("collapsed_boundary_inside_table",{lastTableEnd:before.bounds.at(-1)?.[1]??null});
  const nativeText=(from,to)=>{
    const range=doc.Range(from,to);
    if(!range||Number(wpsConnectorMember(range,"Start"))!==from||Number(wpsConnectorMember(range,"End"))!==to)return null;
    const text=wpsConnectorMember(range,"Text");return typeof text==="string"?text:null;
  };
  const canonical=v=>v.replace(/\r\n/g,"\r");
  let terminalMark=null;try{terminalMark=nativeText(end-1,end);}catch{}
  const rawOffsetProof=end-start===before.raw.length&&before.raw.endsWith("\r");
  const nativeTerminalProof=terminalMark!==null&&canonical(terminalMark)==="\r";
  // In a document containing a table, native positions need not equal the
  // raw Content.Text length. Require the native terminal paragraph mark,
  // exact collapse and outside-table bounds rather than guessing offset.
  if(terminalMark!==null?!nativeTerminalProof:!rawOffsetProof)refuse("terminal_paragraph_mark",{at,nativeTerminalMarkRead:terminalMark!==null,rawOffsetProof});
  let pictureCollection=old.collection,route="Document.InlineShapes.AddPicture";
  if(typeof pictureCollection.AddPicture!=="function"){
    // The documented Range.InlineShapes collection is a scoped alternative
    // when the document collection does not expose its AddPicture method.
    // Use the same native embedding arguments and exact collapsed Range.
    try{pictureCollection=wpsConnectorMember(target,"InlineShapes");}catch{}
    route="Range.InlineShapes.AddPicture";
    if(!pictureCollection||typeof pictureCollection.AddPicture!=="function")refuse("inline_add_picture_unavailable",{at});
  }
  // Exactly one explicitly chosen native representation for the trusted,
  // locally staged file; never try both automatically after a void return.
  if(presentation==="fileUri"&&!input.materialPath.startsWith("/"))refuse("unsupported_material_presentation");
  const floatingCount=()=>{try{const collection=doc.Shapes,n=wpsConnectorMember(collection,"Count");return collection&&Number.isInteger(n)&&n>=0?n:null;}catch{return null;}};
  const floatingBefore=floatingCount();
  const guard=()=>!input.__wpsConnectorTarget?.documentKey||wpsConnectorScope().documentKey===input.__wpsConnectorTarget.documentKey;
  if(hostTemp&&(floatingBefore===null||!guard()))refuse("native_floating_inventory_or_document_unavailable");
  const stage=hostTemp?wpsConnectorWppHostImageStage(input):null;
  const source=stage?stage.source:presentation==="fileUri"?"file://"+input.materialPath.split("/").map(encodeURIComponent).join("/"):input.materialPath;
  const materialProof=stage?stage.proof:wpsConnectorImageServerPathDiagnostic(input);
  const materialDiagnostics=(verified=false)=>({...materialProof,...(stage?{hostTempCleanup:verified?(stage.cleanup()?"cleaned":"cleanup_unverified"):"retained_unknown"}:{})});
  if(stage){try{
    const current=wpsConnectorWppStrictDocumentSnapshot(),inventory=wpsConnectorWppStrictInlineImages(doc);
    if(!guard()||current.raw!==before.raw||current.count!==before.count||JSON.stringify(current.bounds)!==JSON.stringify(before.bounds)||JSON.stringify(inventory.images)!==JSON.stringify(old.images)||floatingCount()!==floatingBefore)throw Error();
    const fresh=doc.Range(at,at);if(Number(wpsConnectorMember(fresh,"Start"))!==at||Number(wpsConnectorMember(fresh,"End"))!==at)throw Error();target=fresh;
    if(route==="Range.InlineShapes.AddPicture"){pictureCollection=wpsConnectorMember(target,"InlineShapes");if(!pictureCollection||typeof pictureCollection.AddPicture!=="function")throw Error();}
  }catch{wpsConnectorFail("PLAN_IMAGE_VERIFY_UNAVAILABLE","Native document/anchor changed during host temporary staging; no document write.",{possiblyApplied:false,...materialDiagnostics(true)});}}
  let attempted=false;
  try{
    attempted=true;const returned=pictureCollection.AddPicture(source,false,true,target);
    // Some native bridges return void even after mutating the document.
    // Only the exact +1 inline inventory and anchor can establish an object;
    // do not trust a returned proxy nor size an unrelated preexisting image.
    const inserted= wpsConnectorWppStrictInlineImages(doc),candidate=inserted.images.at(-1),floatingAfter=floatingCount();
    const inventoryOk=inserted.images.length===old.images.length+1&&JSON.stringify(inserted.images.slice(0,-1))===JSON.stringify(old.images)&&candidate?.type===3&&candidate.start>=at&&candidate.start<=at+1&&before.bounds.every(([,b])=>candidate.start>=b)&&candidate.end>candidate.start&&(floatingBefore===null||floatingAfter===floatingBefore);
    if(!inventoryOk){
      const observed=wpsConnectorWppStrictDocumentSnapshot(),rawUnchanged=observed.raw===before.raw,tableBoundsUnchanged=JSON.stringify(observed.bounds)===JSON.stringify(before.bounds);
      const diagnostics={...materialDiagnostics(),nativeReturnedObject:!!returned,materialPresentation:presentation,inlineBefore:old.images.length,inlineAfter:inserted.images.length,floatingBefore,floatingAfter,rawUnchanged,tableBoundsUnchanged,observedNoChange:inserted.images.length===old.images.length&&JSON.stringify(inserted.images)===JSON.stringify(old.images)&&rawUnchanged&&tableBoundsUnchanged&&floatingBefore!==null&&floatingAfter===floatingBefore};
      return {host:"wpp",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"IMAGE_INSERT_UNVERIFIED",message:"Native AddPicture did not prove exactly one newly embedded inline picture at the requested anchor; inspect, never replay automatically.",possiblyApplied:true,replay:false},diagnostics,timings:{totalMs:Date.now()-began}};
    }
    const shape=inserted.collection.Item(candidate.index);
    if(!shape)wpsConnectorFail("IMAGE_INSERT_UNVERIFIED","New native inline object proxy unavailable.");
    wpsConnectorWppSetStrictImageDimensions(shape,format);
    const after=wpsConnectorWppStrictDocumentSnapshot(),now=wpsConnectorWppStrictInlineImages(after.model.document),image=now.images.at(-1);
    const otherImagesPreserved=now.images.length===old.images.length+1&&JSON.stringify(old.images)===JSON.stringify(now.images.slice(0,-1));
    const tablePreserved=JSON.stringify(before.bounds)===JSON.stringify(after.bounds);
    const nativeEnd=Number(wpsConnectorMember(after.model.content,"End"));
    const pos=image&&image.start>=at&&image.start<=at+1&&image.end>image.start&&image.end<=nativeEnd&&before.bounds.every(([,b])=>image.start>=b);
    const outside=image&&nativeEnd-start===after.raw.length?after.raw.slice(0,image.start-start)+after.raw.slice(image.end-start):null;
    const oldOriginal=after.raw===before.raw||outside===before.raw||outside===before.raw+"\r";
    let prefix=null,suffix=null;
    if(pos)try{prefix=nativeText(start,image.start);suffix=nativeText(image.end,nativeEnd);}catch{}
    const nativeRangesChecked=prefix!==null&&suffix!==null;
    const sameOriginal=(actual,old)=>actual===old||actual===old+"\r"||actual+"\r"===old;
    // Remove only the host's known image object marker from the full raw
    // body, at most one new marker; do not normalize ordinary body text.
    const fullBefore=canonical(before.raw),fullAfter=canonical(after.raw);
    const fullRawPreserved=sameOriginal(fullAfter,fullBefore)||
      (fullAfter.length>=fullBefore.length&&[...fullAfter].filter(c=>c==="\x01").length===[...fullBefore].filter(c=>c==="\x01").length+1&&sameOriginal(fullAfter.replace(/\x01(?=\r*$)/,""),fullBefore));
    const nativeOriginal=nativeRangesChecked&&sameOriginal(canonical(prefix+suffix),fullBefore)&&/^\r*$/.test(canonical(suffix))&&fullRawPreserved;
    // Real Mac WPS build21 represents a native inline Picture object as a
    // literal "/" in Content.Text. A slash is ordinary text everywhere
    // else. Accept it only when exactly one newly embedded, one-character
    // native object owns the exact terminal insertion point, and the
    // native outside ranges concatenate to the complete original text.
    // Never globally replace slashes or accept an unconstrained text diff.
    let markerRangeText=null;
    const finalFloatingCount=floatingCount();
    const exactTerminalObject=otherImagesPreserved&&tablePreserved&&image?.type===3&&image.start===at&&image.end===at+1&&candidate.start===image.start&&candidate.end===image.end&&at===end-1&&nativeEnd===end+1&&before.count===after.count&&floatingBefore!==null&&floatingAfter===floatingBefore&&finalFloatingCount===floatingBefore;
    if(exactTerminalObject&&nativeRangesChecked)try{markerRangeText=nativeText(image.start,image.end);}catch{}
    const slashObjectMarkerProof=!!(exactTerminalObject&&nativeRangesChecked&&nativeTerminalProof&&canonical(suffix)===canonical(terminalMark)&&canonical(prefix+suffix)===fullBefore&&fullAfter===canonical(prefix)+"/"+canonical(suffix)&&["/","\x01"].includes(markerRangeText));
    const originalTextPreserved=nativeRangesChecked?(nativeOriginal||slashObjectMarkerProof):(rawOffsetProof&&oldOriginal);
    const dimensionsVerified=!!image&&core.verifiedImageDimensionsMatch(format,image);
    const embedded=image?.type===3;const ok=guard()&&otherImagesPreserved&&tablePreserved&&pos&&originalTextPreserved&&dimensionsVerified&&embedded;
    return {host:"wpp",status:ok?"completed":"stopped",blocksOk:ok,image,materialDigest:input.materialMeta.sha256,scope:"inlineOnly",verification:{ok,status:ok?"passed":"mismatch",positionVerified:!!pos,dimensionsVerified,embedded,originalTextPreserved,otherImagesPreserved,floatingImagesNotCovered:true,otherTablesPreserved:tablePreserved,boundaryProof:nativeRangesChecked?"native_ranges":"exact_raw_offsets",nativeRoute:route,materialPresentation:presentation,nativeReturnedObject:!!returned,boundaryDiagnostics:{oldContentLength:before.raw.length,newContentLength:after.raw.length,oldNativeEnd:end,newNativeEnd:nativeEnd,tableCount:before.bounds.length,nativeTerminalProof,nativeRangesChecked,slashObjectMarkerProof,markerRangeVerified:slashObjectMarkerProof,finalFloatingCount}},diagnostics:materialDiagnostics(ok),timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"IMAGE_INSERT_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};
  }catch(error){return {host:"wpp",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:error.code||"IMAGE_INSERT_UNVERIFIED",message:stage?"Native host-staged image insertion outcome unverified; inspect, no replay.":error.message,possiblyApplied:attempted,replay:false},diagnostics:materialDiagnostics(),timings:{totalMs:Date.now()-began}};}
}
function wpsConnectorWppFormatImageVerified(input={}){
  const began=Date.now(),core=globalThis.ConnectorIncremental,format=core.verifiedImageDimensions(input),expected=input.expected;
  if(input.operationScope?.mode==="selection"||!Object.keys(format).length||!expected||!Number.isInteger(expected.index)||expected.index<1||!Number.isInteger(expected.start)||!Number.isInteger(expected.end)||!Number.isFinite(expected.width)||!Number.isFinite(expected.height))wpsConnectorFail("PLAN_IMAGE_TARGET_INVALID","Explicit readback image index, range and dimensions required.");
  const rev=wpsConnectorWppRevisionState();if(rev.trackChangesState||rev.revisionCount!==0)wpsConnectorFail("PLAN_IMAGE_VERIFY_UNAVAILABLE","Verified resize requires no tracked changes.");
  const before=wpsConnectorWppStrictDocumentSnapshot(),old=wpsConnectorWppStrictInlineImages(before.model.document),target=old.images[expected.index-1];
  if(!target||target.type!==3||target.start!==expected.start||target.end!==expected.end||!core.verifiedImageDimensionsMatch({width:expected.width,height:expected.height},target)||format.lockAspectRatio!==undefined&&target.lockAspectRatio===null)wpsConnectorFail("PLAN_IMAGE_TARGET_CHANGED","Exact native picture identity or requested property not proven.");
  let attempted=false;
  try{
    attempted=true;wpsConnectorWppSetStrictImageDimensions(old.collection.Item(expected.index),format);
    const after=wpsConnectorWppStrictDocumentSnapshot(),now=wpsConnectorWppStrictInlineImages(after.model.document),image=now.images[expected.index-1];
    const otherImagesPreserved=now.images.length===old.images.length&&JSON.stringify(now.images.filter(x=>x.index!==expected.index))===JSON.stringify(old.images.filter(x=>x.index!==expected.index));
    const unchanged=before.raw===after.raw&&JSON.stringify(before.bounds)===JSON.stringify(after.bounds),dimensionsVerified=image&&image.start===target.start&&image.end===target.end&&core.verifiedImageDimensionsMatch(format,image);
    const ok=!!(otherImagesPreserved&&unchanged&&dimensionsVerified);
    return {host:"wpp",status:ok?"completed":"stopped",blocksOk:ok,image,scope:"inlineOnly",verification:{ok,status:ok?"passed":"mismatch",dimensionsVerified:!!dimensionsVerified,originalTextAndTablesPreserved:unchanged,otherImagesPreserved,floatingImagesNotCovered:true},timings:{totalMs:Date.now()-began},...(!ok?{failure:{code:"IMAGE_FORMAT_UNVERIFIED",possiblyApplied:true,replay:false}}:{})};
  }catch(error){return {host:"wpp",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:error.code||"IMAGE_FORMAT_UNVERIFIED",message:error.message,possiblyApplied:attempted,replay:false},timings:{totalMs:Date.now()-began}};}
}
function wpsConnectorWppInsertImage(input = {}) {
  wpsConnectorApplyOperationScope(input);
  const source = wpsConnectorWppImageSource(input);
  const collections = wpsConnectorWppImageCollections();
  const selection = wpsConnectorApp().Selection;
  const before = wpsConnectorWppImageTotal();
  let shape = null;
  let lastError = null;
  const inline = collections.find((item) => item.collectionType === "inline")?.collection;
  const floating = collections.find((item) => item.collectionType === "shape")?.collection;
  const sources = /^https?:/i.test(source) || /^file:/i.test(source) ? [source] : [source, "file://" + source];
  const attempts = [];
  for (const candidate of sources) {
    attempts.push(["InlineShapes.AddPicture(range)", () => inline?.AddPicture?.(candidate, false, true, selection?.Range)]);
    attempts.push(["InlineShapes.AddPicture", () => inline?.AddPicture?.(candidate)]);
    attempts.push(["Selection.InlineShapes.AddPicture", () => selection?.InlineShapes?.AddPicture?.(candidate, false, true)]);
    attempts.push(["Selection.InlineShapes.AddPicture(simple)", () => selection?.InlineShapes?.AddPicture?.(candidate)]);
    attempts.push(["Shapes.AddPicture", () => floating?.AddPicture?.(candidate, false, true, 0, 0, input.width || -1, input.height || -1)]);
    attempts.push(["Shapes.AddPicture(simple)", () => floating?.AddPicture?.(candidate)]);
  }
  const errors = [];
  for (const [label, attempt] of attempts) {
    try {
      shape = attempt();
      if (shape || wpsConnectorWppImageTotal() > before) {
        if (wpsConnectorWppImageTotal() > before) break;
      }
    } catch (error) {
      lastError = error;
      errors.push({ attempt: label, message: error?.message || String(error) });
    }
  }
  const after = wpsConnectorWppImageTotal();
  if (after <= before) {
    wpsConnectorFail("IMAGE_INSERT_FAILED", "WPS Writer did not add the image to InlineShapes or Shapes.", { source, hostMessage: lastError?.message || "", attempts: errors });
  }
  const imageIndex = after;
  const found = wpsConnectorWppFindImage({ imageIndex });
  const applied = wpsConnectorWppApplyImageFormat(found.shape, input);
  return { host: "wpp", insertedImage: true, imageIndex, source, collectionType: found.collectionType, sourceType: found.sourceType, applied, ...wpsConnectorWppImageItem(found.shape, imageIndex, found) };
}
function wpsConnectorWppFormatImage(input = {}) {
  const { shape, imageIndex, collectionType, sourceType, collectionIndex } = wpsConnectorWppFindImage(input);
  const applied = wpsConnectorWppApplyImageFormat(shape, input);
  return { host: "wpp", formattedImage: true, imageIndex, collectionType, sourceType, applied, ...wpsConnectorWppImageItem(shape, imageIndex, { collectionType, sourceType, collectionIndex }) };
}
function wpsConnectorWppDeleteImage(input = {}) {
  const { shape, imageIndex, collectionType, sourceType } = wpsConnectorWppFindImage(input);
  try {
    if (typeof shape.Delete === "function") shape.Delete();
    else wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer image deletion is not available.");
  } catch (error) {
    if (error?.code) throw error;
    wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer failed to delete image.", { hostMessage: error.message });
  }
  return { host: "wpp", deletedImage: true, imageIndex, collectionType, sourceType, imageCount: wpsConnectorWppImageTotal() };
}
function wpsConnectorWppComments() {
  const comments = wpsConnectorApp().ActiveDocument?.Comments;
  if (!comments) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer Comments API is not available.");
  return comments;
}
function wpsConnectorWppSelectionRangeDetails() {
  const range = wpsConnectorApp().Selection?.Range;
  if (!range) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer selection range is not available.");
  const start = Number(wpsConnectorMember(range, "Start") || 0);
  const end = Number(wpsConnectorMember(range, "End") || start);
  const text = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(range.Text));
  return { range, requestedStart: null, requestedEnd: null, resolvedStart: start, resolvedEnd: end, resolvedText: text, exactMatch: true, attempts: [{ label: "current-selection", nativeStart: start, nativeEnd: end, resolvedText: text, exactMatch: true }] };
}
function wpsConnectorWppCommentRange(input = {}) {
  const hasStart = input.start !== undefined || input.end !== undefined;
  if (!hasStart) return wpsConnectorWppSelectionRangeDetails();
  return wpsConnectorWppResolveRange(input);
}
function wpsConnectorWppResolvedFromRange(range, expectedText = "") {
  const nativeStart = Number(wpsConnectorMember(range, "Start"));
  const nativeEnd = Number(wpsConnectorMember(range, "End"));
  const resolvedText = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(range.Text));
  const expected = String(expectedText || "");
  const exactMatch = expected ? resolvedText === expected : true;
  return { range, requestedStart: null, requestedEnd: null, resolvedStart: null, resolvedEnd: null, nativeStart, nativeEnd, requestedText: expected, resolvedText, exactMatch, attempts: [{ label: "native-range", nativeStart, nativeEnd, resolvedText, expectedText: expected, exactMatch }] };
}
function wpsConnectorWppCommentRangeFromNative(target) {
  const document = wpsConnectorApp().ActiveDocument;
  const range = target.range ? wpsConnectorWppRangeDuplicate(target.range) : document?.Range?.(target.nativeStart, target.nativeEnd);
  if (!range) wpsConnectorFail("RANGE_RESOLUTION_FAILED", "WPS Writer failed to create native comment range.", { target });
  const resolved = wpsConnectorWppResolvedFromRange(range, target.text);
  return { ...resolved, requestedStart: target.start, requestedEnd: target.end, resolvedStart: target.start, resolvedEnd: target.end, attempts: [{ label: "native-find-result", nativeStart: resolved.nativeStart, nativeEnd: resolved.nativeEnd, resolvedText: resolved.resolvedText, expectedText: target.text, exactMatch: resolved.exactMatch }] };
}
function wpsConnectorWppCommentText(comment) {
  return String(wpsConnectorCall(comment?.Range?.Text) || wpsConnectorCall(comment?.Text) || "").replace(/\r+$/g, "");
}
function wpsConnectorWppCommentRangeText(comment) {
  return String(wpsConnectorCall(comment?.Scope?.Text) || wpsConnectorCall(comment?.Reference?.Text) || "").replace(/\r+$/g, "");
}
function wpsConnectorWppCommentSignature(comment) {
  return [wpsConnectorMember(comment, "Author"), wpsConnectorWppCommentText(comment), wpsConnectorWppCommentRangeText(comment), wpsConnectorMember(comment, "Date")].map((v) => String(v || "")).join("\u001f");
}
function wpsConnectorWppStableCommentId(comment, index) {
  const signature = wpsConnectorWppCommentSignature(comment);
  if (!wpsConnectorCommentIdMap[signature]) wpsConnectorCommentIdMap[signature] = "comment-" + wpsConnectorHash(signature || String(index));
  return wpsConnectorCommentIdMap[signature];
}
function wpsConnectorWppCommentItem(comment, index) {
  const dateValue = wpsConnectorMember(comment, "Date");
  return {
    index,
    commentId: wpsConnectorWppStableCommentId(comment, index),
    nativeCommentId: String(wpsConnectorMember(comment, "ID") || index),
    commentIdStable: true,
    author: String(wpsConnectorMember(comment, "Author") || ""),
    text: wpsConnectorWppCommentText(comment),
    rangeText: wpsConnectorWppCommentRangeText(comment),
    createdAt: dateValue ? String(dateValue) : "",
  };
}
function wpsConnectorWppCommentSummaryItem(comment, index) {
  const nativeCommentId = String(wpsConnectorMember(comment, "ID") || index);
  return {
    index,
    commentId: nativeCommentId ? `native-${nativeCommentId}` : `index-${index}`,
    nativeCommentId,
    author: String(wpsConnectorMember(comment, "Author") || ""),
    rangeText: wpsConnectorWppCommentRangeText(comment),
  };
}
function wpsConnectorWppReadComments(input = {}) {
  const comments = wpsConnectorWppComments();
  const count = Number(wpsConnectorMember(comments, "Count") || 0);
  const summaryOnly = input.summaryOnly === true;
  const sinceCommentId = String(input.sinceCommentId || "").trim();
  const items = [];
  let include = sinceCommentId ? false : true;
  for (let i = 1; i <= count; i += 1) {
    try {
      const comment = comments.Item(i);
      const item = summaryOnly ? wpsConnectorWppCommentSummaryItem(comment, i) : wpsConnectorWppCommentItem(comment, i);
      if (sinceCommentId && !include && (item.commentId === sinceCommentId || item.nativeCommentId === sinceCommentId)) { include = true; continue; }
      if (!include) continue;
      items.push(item);
    } catch {}
  }
  return { host: "wpp", count, returnedCount: items.length, summaryOnly, sinceCommentId: sinceCommentId || undefined, comments: items };
}
function wpsConnectorWppFindComment(input = {}) {
  const comments = wpsConnectorWppComments();
  const count = Number(wpsConnectorMember(comments, "Count") || 0);
  if (input.index !== undefined) {
    const index = wpsConnectorInteger(input.index, "index", 1);
    if (index > count) wpsConnectorFail("COMMENT_NOT_FOUND", `Comment not found: ${index}`, { index, commentCount: count });
    return { comments, comment: comments.Item(index), index, count };
  }
  const id = String(input.commentId || "").trim();
  if (!id) wpsConnectorFail("INVALID_ARGUMENT", "index or commentId is required.", { fields: ["index", "commentId"] });
  for (let i = 1; i <= count; i += 1) {
    const comment = comments.Item(i);
    if (wpsConnectorWppStableCommentId(comment, i) === id || String(wpsConnectorMember(comment, "ID") || i) === id) return { comments, comment, index: i, count };
  }
  wpsConnectorFail("COMMENT_NOT_FOUND", `Comment not found: ${id}`, { commentId: id, commentCount: count });
}
function wpsConnectorWppAddCommentsVerified(input={}){
  const items=input.items,fail=(m,possiblyApplied=false)=>wpsConnectorFail("COMMENT_UNVERIFIED",m,{possiblyApplied});
  if(!Array.isArray(items)||!items.length||items.length>20||items.some(x=>!x||!Number.isInteger(x.nativeStart)||!Number.isInteger(x.nativeEnd)||x.nativeStart<0||x.nativeEnd<=x.nativeStart||typeof x.expectedText!=="string"||!x.expectedText||x.expectedText.length>1000||typeof x.text!=="string"||!x.text.trim()||x.text.length>1000||Object.keys(x).some(k=>!["nativeStart","nativeEnd","expectedText","text"].includes(k))))fail("1–20 exact native ranges, expected text and comments required.");
  if(items.some((x,i)=>items.some((y,j)=>i!==j&&x.nativeStart<y.nativeEnd&&y.nativeStart<x.nativeEnd)))fail("Comment targets overlap.");
  const before=wpsConnectorWppStrictDocumentSnapshot(),doc=before.model.document,comments=doc.Comments;
  if(!comments||typeof comments.Add!=="function"||typeof doc.Range!=="function")fail("Native comment insertion unavailable.");
  const inventory=()=>{
    const count=wpsConnectorMember(comments,"Count");if(!Number.isInteger(count)||count<0||count>200)throw Error("Native comments inventory unavailable or exceeds 200.");
    return Array.from({length:count},(_,i)=>{const c=comments.Item(i+1),scope=wpsConnectorMember(c,"Scope"),start=wpsConnectorMember(scope,"Start"),end=wpsConnectorMember(scope,"End"),raw=wpsConnectorMember(wpsConnectorMember(c,"Range"),"Text"),anchor=wpsConnectorMember(scope,"Text");if(!Number.isInteger(start)||!Number.isInteger(end)||end<=start||typeof raw!=="string"||typeof anchor!=="string")throw Error("Native comment anchor/content unavailable.");return {id:String(wpsConnectorMember(c,"ID")||""),start,end,anchor:wpsConnectorWppNormalizeRangeText(anchor),text:raw.replace(/\r+$/,"")};});
  };
  let baseline;try{baseline=inventory();}catch{fail("Complete native comment baseline unavailable.");}
  const targets=items.map(x=>{const range=doc.Range(x.nativeStart,x.nativeEnd);if(Number(wpsConnectorMember(range,"Start"))!==x.nativeStart||Number(wpsConnectorMember(range,"End"))!==x.nativeEnd||wpsConnectorWppNormalizeRangeText(wpsConnectorMember(range,"Text"))!==x.expectedText)fail("Exact native comment anchor changed.");if(baseline.some(c=>c.start===x.nativeStart&&c.end===x.nativeEnd&&c.text===x.text))fail("Identical comment already exists at target.");return {x,range};});
  const results=[];let attempted=false,previous=baseline;
  try{for(const {x,range} of targets){
    attempted=true;comments.Add(range,x.text);const after=inventory();
    const matches=after.filter(c=>c.start===x.nativeStart&&c.end===x.nativeEnd&&c.anchor===x.expectedText&&c.text===x.text);
    if(after.length!==previous.length+1||matches.length!==1||JSON.stringify(after.filter(c=>c!==matches[0]))!==JSON.stringify(previous))throw Error("Native new comment count, content or anchor mismatch.");
    previous=after;results.push({nativeStart:x.nativeStart,nativeEnd:x.nativeEnd,verified:true});
  }
  const final=wpsConnectorWppStrictDocumentSnapshot(),ok=before.raw===final.raw&&JSON.stringify(before.bounds)===JSON.stringify(final.bounds);
  return {host:"wpp",status:ok?"completed":"stopped",blocksOk:ok,results,verification:{ok,status:ok?"passed":"mismatch",verifiedComments:results.length,originalTextAndTablesPreserved:ok,previousCommentsPreserved:true},...(!ok?{failure:{code:"COMMENT_UNVERIFIED",possiblyApplied:attempted,replay:false}}:{})};
  }catch(e){return {host:"wpp",status:"stopped",blocksOk:false,results,verification:{ok:false,status:"unknown",verifiedComments:results.length},failure:{code:"COMMENT_UNVERIFIED",message:e.message,possiblyApplied:attempted,replay:false}};}
}
function wpsConnectorWppAddCommentResolved(input = {}, resolved) {
  const text = String(input.text || "").trim();
  if (!text) wpsConnectorFail("INVALID_ARGUMENT", "comment text is required.", { field: "text" });
  if (!resolved.exactMatch && input.allowInexact !== true) wpsConnectorFail("RANGE_MAPPING_DRIFT", "Comment range does not exactly match the requested anchor.", { requestedArgs: input, resolvedText: resolved.resolvedText, fallbackAttempts: resolved.attempts });
  const comments = wpsConnectorWppComments();
  const before = Number(wpsConnectorMember(comments, "Count") || 0);
  let addedComment = null;
  try { addedComment = comments.Add(resolved.range, text); } catch (error) { wpsConnectorFail("COMMENT_INSERT_FAILED", "WPS Writer failed to add a real comment.", { hostMessage: error.message, requestedArgs: input, fallbackAttempts: resolved.attempts }); }
  if (input.author && addedComment) {
    try { addedComment.Author = String(input.author); } catch {}
  }
  const after = Number(wpsConnectorMember(comments, "Count") || 0);
  if (after <= before) wpsConnectorFail("COMMENT_INSERT_FAILED", "WPS Writer did not increase the Comments count after insertion.", { before, after, requestedArgs: input, fallbackAttempts: resolved.attempts });
  let item = null;
  for (let i = after; i >= 1; i -= 1) {
    try {
      const candidate = wpsConnectorWppCommentItem(comments.Item(i), i);
      if (candidate.text === text && (!resolved.resolvedText || candidate.rangeText === resolved.resolvedText || resolved.resolvedText.includes(candidate.rangeText) || candidate.rangeText.includes(resolved.resolvedText))) { item = candidate; break; }
    } catch {}
  }
  if (!item && addedComment) {
    try { item = wpsConnectorWppCommentItem(addedComment, after); } catch {}
  }
  if (!item) wpsConnectorFail("COMMENT_INSERTED_BUT_UNVERIFIED", "Comment count increased but the inserted comment could not be verified.", { before, after, text, rangeText: resolved.resolvedText, requestedArgs: input, fallbackAttempts: resolved.attempts });
  if (input.verify !== false && resolved.resolvedText && item.rangeText !== resolved.resolvedText) wpsConnectorFail("COMMENT_INSERTED_BUT_UNVERIFIED", "Inserted comment range did not match the requested anchor.", { before, after, text, expectedRangeText: resolved.resolvedText, actualRangeText: item.rangeText, requestedArgs: input, fallbackAttempts: resolved.attempts });
  return { host: "wpp", added: true, commentIndex: item.index, commentId: item.commentId, nativeCommentId: item.nativeCommentId, commentIdStable: item.commentIdStable, text: item.text || text, rangeText: item.rangeText, author: item.author, requestedStart: resolved.requestedStart, requestedEnd: resolved.requestedEnd, resolvedStart: resolved.resolvedStart, resolvedEnd: resolved.resolvedEnd, resolvedText: resolved.resolvedText, exactMatch: resolved.exactMatch, attempts: resolved.attempts };
}
function wpsConnectorWppAddComment(input = {}) {
  if (input.start === undefined && input.end === undefined) wpsConnectorApplyOperationScope(input);
  const resolved = wpsConnectorWppCommentRange(input);
  return wpsConnectorWppAddCommentResolved(input, resolved);
}
function wpsConnectorWppAddCommentByText(input = {}) {
  const query = String(input.query || "").trim();
  if (!query) wpsConnectorFail("INVALID_ARGUMENT", "query is required.", { field: "query" });
  const targets = wpsConnectorWppTextTargets({ ...input, maxResults: input.maxResults || 1000 }).targets;
  if (targets.length !== 1) wpsConnectorFail("AMBIGUOUS_MATCH", "add_comment_by_text requires exactly one target occurrence.", { query, count: targets.length, occurrence: input.occurrence });
  const resolved = wpsConnectorWppCommentRangeFromNative(targets[0]);
  return { ...wpsConnectorWppAddCommentResolved({ ...input, start: targets[0].start, end: targets[0].end }, resolved), query, occurrence: input.occurrence ?? "first" };
}
function wpsConnectorWppAddCommentsBatch(input = {}) {
  const items = Array.isArray(input.items) ? input.items : [];
  if (!items.length) wpsConnectorFail("INVALID_ARGUMENT", "items must be a non-empty array.", { field: "items" });
  const verify = input.verify !== false;
  const resolvedItems = items.map((item, index) => {
    const query = String(item.query || "").trim();
    if (!query) wpsConnectorFail("INVALID_ARGUMENT", "item.query is required.", { index, field: "query" });
    const targets = wpsConnectorWppTextTargets({ ...item, maxResults: item.maxResults || 1000 }).targets;
    if (targets.length !== 1) wpsConnectorFail("AMBIGUOUS_MATCH", "Batch comment item requires exactly one target occurrence.", { index, query, count: targets.length, occurrence: item.occurrence });
    return { index, input: item, target: targets[0] };
  });
  const ordered = String(input.mode || "reverse-order") === "forward-order" ? resolvedItems : [...resolvedItems].sort((a, b) => Number(b.target.nativeStart ?? b.target.start ?? 0) - Number(a.target.nativeStart ?? a.target.start ?? 0));
  const results = [];
  const started = Date.now();
  for (const item of ordered) {
    try {
      const resolved = wpsConnectorWppCommentRangeFromNative(item.target);
      const result = wpsConnectorWppAddCommentResolved({ ...item.input, text: item.input.text, author: item.input.author, start: item.target.start, end: item.target.end, verify }, resolved);
      results.push({ itemIndex: item.index, ok: true, query: item.input.query, commentId: result.commentId, commentIndex: result.commentIndex, rangeText: result.rangeText, exactMatch: result.exactMatch });
    } catch (error) {
      results.push({ itemIndex: item.index, ok: false, query: item.input.query, expected: item.target.text, actual: error.details?.actualRangeText || error.details?.resolvedText || "", error: { code: error.code || "COMMENT_INSERT_FAILED", message: error.message, details: error.details || {} } });
      if (input.continueOnError !== true) break;
    }
  }
  results.sort((a, b) => a.itemIndex - b.itemIndex);
  const failed = results.filter((item) => !item.ok);
  if (failed.length) wpsConnectorFail("COMMENT_BATCH_FAILED", "One or more batch comments failed.", { failed, results, elapsedMs: Date.now() - started });
  return { host: "wpp", added: true, addedCount: results.length, requestedCount: items.length, mode: input.mode || "reverse-order", verify, elapsedMs: Date.now() - started, results };
}
function wpsConnectorWppDeleteComment(input = {}) {
  const found = wpsConnectorWppFindComment(input);
  try {
    if (typeof found.comment.Delete === "function") found.comment.Delete();
    else wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer comment deletion is not available.");
  } catch (error) {
    if (error?.code) throw error;
    wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer failed to delete comment.", { hostMessage: error.message });
  }
  return { host: "wpp", deleted: true, commentIndex: found.index, commentId: wpsConnectorWppStableCommentId(found.comment, found.index), nativeCommentId: String(wpsConnectorMember(found.comment, "ID") || found.index) };
}
function wpsConnectorWppRevisionCollection() {
  const document = wpsConnectorApp().ActiveDocument;
  if (!document) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer active document is not available.");
  const revisions = document.Revisions;
  if (!revisions) wpsConnectorFail("TRACK_CHANGES_UNSUPPORTED", "WPS Writer Revisions API is not available.", { capability: "Revisions" });
  return { document, revisions };
}
function wpsConnectorWppSetTrackChanges(input = {}) {
  const document = wpsConnectorApp().ActiveDocument;
  if (!document) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer active document is not available.");
  if (typeof input.enabled !== "boolean") wpsConnectorFail("INVALID_ARGUMENT", "enabled must be boolean.", { field: "enabled", value: input.enabled });
  try { document.TrackRevisions = input.enabled ? true : false; }
  catch (error) { wpsConnectorFail("TRACK_CHANGES_UNSUPPORTED", "WPS Writer TrackRevisions API is not available.", { hostMessage: error.message, requestedArgs: input }); }
  let enabled = input.enabled;
  try { enabled = Boolean(wpsConnectorMember(document, "TrackRevisions")); } catch {}
  return { host: "wpp", enabled };
}
function wpsConnectorWppRevisionItem(revision, index) {
  const dateValue = wpsConnectorMember(revision, "Date");
  return { index, revisionId: String(wpsConnectorMember(revision, "ID") || index), type: String(wpsConnectorMember(revision, "Type") || ""), author: String(wpsConnectorMember(revision, "Author") || ""), rangeText: wpsConnectorWppNormalizeRangeText(wpsConnectorCall(revision?.Range?.Text)), createdAt: dateValue ? String(dateValue) : "" };
}
function wpsConnectorWppReadRevisions() {
  const { revisions } = wpsConnectorWppRevisionCollection();
  const count = Number(wpsConnectorMember(revisions, "Count") || 0);
  const items = [];
  for (let i = 1; i <= count; i += 1) { try { items.push(wpsConnectorWppRevisionItem(revisions.Item(i), i)); } catch {} }
  return { host: "wpp", count, revisions: items };
}
function wpsConnectorWppRevision(input = {}) {
  const { revisions } = wpsConnectorWppRevisionCollection();
  const count = Number(wpsConnectorMember(revisions, "Count") || 0);
  const index = wpsConnectorInteger(input.index, "index", 1);
  if (index > count) wpsConnectorFail("REVISION_NOT_FOUND", "Revision not found: " + index, { index, revisionCount: count });
  return { revisions, revision: revisions.Item(index), index, count };
}
function wpsConnectorWppAcceptRevision(input = {}) {
  const found = wpsConnectorWppRevision(input);
  try { if (typeof found.revision.Accept === "function") found.revision.Accept(); else wpsConnectorFail("TRACK_CHANGES_UNSUPPORTED", "Revision.Accept is not available."); }
  catch (error) { if (error?.code) throw error; wpsConnectorFail("TRACK_CHANGES_UNSUPPORTED", "WPS Writer failed to accept revision.", { hostMessage: error.message, requestedArgs: input }); }
  return { host: "wpp", accepted: true, index: found.index };
}
function wpsConnectorWppRejectRevision(input = {}) {
  const found = wpsConnectorWppRevision(input);
  try { if (typeof found.revision.Reject === "function") found.revision.Reject(); else wpsConnectorFail("TRACK_CHANGES_UNSUPPORTED", "Revision.Reject is not available."); }
  catch (error) { if (error?.code) throw error; wpsConnectorFail("TRACK_CHANGES_UNSUPPORTED", "WPS Writer failed to reject revision.", { hostMessage: error.message, requestedArgs: input }); }
  return { host: "wpp", rejected: true, index: found.index };
}
function wpsConnectorWppAcceptAllRevisions() {
  const { document, revisions } = wpsConnectorWppRevisionCollection();
  const before = Number(wpsConnectorMember(revisions, "Count") || 0);
  try { if (typeof document.AcceptAllRevisions === "function") document.AcceptAllRevisions(); else if (typeof revisions.AcceptAll === "function") revisions.AcceptAll(); else wpsConnectorFail("TRACK_CHANGES_UNSUPPORTED", "Accept all revisions API is not available."); }
  catch (error) { if (error?.code) throw error; wpsConnectorFail("TRACK_CHANGES_UNSUPPORTED", "WPS Writer failed to accept all revisions.", { hostMessage: error.message }); }
  return { host: "wpp", acceptedAll: true, before };
}
function wpsConnectorWppRejectAllRevisions() {
  const { document, revisions } = wpsConnectorWppRevisionCollection();
  const before = Number(wpsConnectorMember(revisions, "Count") || 0);
  try { if (typeof document.RejectAllRevisions === "function") document.RejectAllRevisions(); else if (typeof revisions.RejectAll === "function") revisions.RejectAll(); else wpsConnectorFail("TRACK_CHANGES_UNSUPPORTED", "Reject all revisions API is not available."); }
  catch (error) { if (error?.code) throw error; wpsConnectorFail("TRACK_CHANGES_UNSUPPORTED", "WPS Writer failed to reject all revisions.", { hostMessage: error.message }); }
  return { host: "wpp", rejectedAll: true, before };
}

function wpsConnectorWppReleaseAfterTable(table, input = {}) {
  const result = { released: false, method: "" };
  if (input.releaseSelection === false || !table) return result;
  const app = wpsConnectorApp();
  const selection = app.Selection;
  try {
    const range = table.Range;
    if (range && typeof range.Collapse === "function") {
      range.Collapse(0);
      if (input.ensureTrailingParagraph !== false && typeof range.InsertParagraphAfter === "function") {
        try { range.InsertParagraphAfter(); range.Collapse(0); } catch {}
      }
      if (typeof range.Select === "function") { range.Select(); result.released = true; result.method = "table-range-collapse-end"; return result; }
    }
  } catch (error) { result.warning = error.message; }
  try {
    if (selection && typeof selection.EndKey === "function") { selection.EndKey(6); result.released = true; result.method = "selection-endkey"; return result; }
  } catch (error) { result.warning = result.warning || error.message; }
  try {
    if (selection && typeof selection.MoveRight === "function") { selection.MoveRight(1, 1); result.released = true; result.method = "selection-moveright"; return result; }
  } catch (error) { result.warning = result.warning || error.message; }
  return result;
}

function wpsConnectorWppTablePosition(table) {
  const range = wpsConnectorSafeGet(table, "Range");
  const start = Number(wpsConnectorSafeGet(range, "Start"));
  const end = Number(wpsConnectorSafeGet(range, "End"));
  return { start: Number.isFinite(start) ? start : null, end: Number.isFinite(end) ? end : null };
}

function wpsConnectorWppResolveInsertedTable(table, fallbackOneBased) {
  const document = wpsConnectorApp().ActiveDocument;
  const tables = document?.Tables;
  const count = Number(wpsConnectorMember(tables, "Count") || 0);
  const insertedPosition = wpsConnectorWppTablePosition(table);
  if (tables && insertedPosition.start !== null) {
    let nearest = null;
    for (let oneBased = 1; oneBased <= count; oneBased += 1) {
      let candidate = null;
      try { candidate = tables.Item(oneBased); } catch { continue; }
      if (candidate === table) return { tableIndex: oneBased, method: "object-identity", position: insertedPosition };
      const position = wpsConnectorWppTablePosition(candidate);
      if (position.start === insertedPosition.start && position.end === insertedPosition.end) return { tableIndex: oneBased, method: "range-exact", position: insertedPosition };
      if (position.start !== null) {
        const distance = Math.abs(position.start - insertedPosition.start);
        if (!nearest || distance < nearest.distance) nearest = { oneBased, distance };
      }
    }
    if (nearest && nearest.distance === 0) return { tableIndex: nearest.oneBased, method: "range-nearest", position: insertedPosition };
  }
  return { tableIndex: fallbackOneBased || count || 1, method: "count-fallback", position: insertedPosition };
}

function wpsConnectorWppTableValueText(value) {
  return String(value ?? "");
}

function wpsConnectorWppVerifyTableValueSamples(table, values, rowCount, columnCount) {
  const points = [[1, 1], [1, columnCount], [rowCount, 1], [rowCount, columnCount]];
  if (rowCount > 2) points.push([Math.ceil(rowCount / 2), Math.ceil(columnCount / 2)]);
  const seen = new Set();
  const samples = [];
  for (const [row, column] of points) {
    const key = `${row}:${column}`;
    if (seen.has(key)) continue;
    seen.add(key);
    const expected = wpsConnectorWppTableValueText(values[row - 1]?.[column - 1]);
    const actual = wpsConnectorWppTableCellText(table, row, column);
    samples.push({ row, column, expected, actual, ok: actual === expected });
  }
  return { ok: samples.every((item) => item.ok), samples };
}

function wpsConnectorWppReadTableValueMatrix(table, rowCount, columnCount) {
  const values = [];
  for (let row = 1; row <= rowCount; row += 1) {
    const next = [];
    for (let column = 1; column <= columnCount; column += 1) next.push(wpsConnectorWppTableCellText(table, row, column));
    values.push(next);
  }
  return values;
}

function wpsConnectorWppRestoreTableValues(table, values) {
  const errors = [];
  for (let row = 1; row <= values.length; row += 1) {
    for (let column = 1; column <= (values[row - 1] || []).length; column += 1) {
      try { wpsConnectorWppCellRangeForText(table.Cell(row, column)).Text = String(values[row - 1]?.[column - 1] ?? ""); } catch (error) { errors.push({ row, column, message: error.message }); }
    }
  }
  return { ok: errors.length === 0, errors: errors.slice(0, 20), errorCount: errors.length };
}

function wpsConnectorWppWriteTableValues(table, values, rowCount, columnCount, input = {}) {
  const started = Date.now();
  const matrix = Array.from({ length: rowCount }, (_, row) => Array.from({ length: columnCount }, (_, column) => wpsConnectorWppTableValueText(values[row]?.[column])));
  // WPS Writer can synchronously hang when Row.Range.Text receives table's
  // internal cell markers. Keep that optimization opt-in until a specific WPS
  // build proves it safe; the normal sync path must remain interruptible.
  const canUseRowBulkPath = input.fastPath === "row-range-bulk"
    && matrix.every((row) => row.every((value) => !/[\t\r\n\x07]/.test(value)));
  const originalValues = canUseRowBulkPath && input.skipOriginalRead !== true
    ? wpsConnectorWppReadTableValueMatrix(table, rowCount, columnCount)
    : null;
  let fastPathError = "";
  if (canUseRowBulkPath) {
    try {
      for (let row = 1; row <= rowCount; row += 1) {
        const rowObject = wpsConnectorSafeGet(table, "Rows") ? wpsConnectorSafeGet(table.Rows, "Item", row) : null;
        const rowRange = wpsConnectorSafeGet(rowObject, "Range");
        if (!rowRange) throw new Error("WPS Writer table row range is not available.");
        // Word-compatible table row text: cell markers are preserved so the
        // host keeps the table structure while replacing one row per call.
        rowRange.Text = `${matrix[row - 1].join("\r\x07")}\r\x07`;
      }
      const verification = wpsConnectorWppVerifyTableValueSamples(table, matrix, rowCount, columnCount);
      if (verification.ok) {
        const durationMs = Date.now() - started;
        return { writtenCells: rowCount * columnCount, writePath: "row-range-bulk", fastPath: "row-range-bulk", hostCallsSaved: Math.max(0, rowCount * columnCount - rowCount), affectedCells: rowCount * columnCount, fallbackCellCount: 0, verification, durationMs, elapsedMs: durationMs };
      }
      fastPathError = "row-range-readback-mismatch";
      if (originalValues) wpsConnectorWppRestoreTableValues(table, originalValues);
    } catch (error) {
      // The row text form is not supported by some WPS builds. Restore using
      // the established cell path below, which is slower but deterministic.
      fastPathError = error.message || "row-range-write-failed";
      if (originalValues) wpsConnectorWppRestoreTableValues(table, originalValues);
    }
  } else {
    fastPathError = input.fastPath === "per-cell" ? "wpp-safe-cell-path" : "row-range-bulk-disabled-by-default";
  }
  let writtenCells = 0;
  const errors = [];
  for (let row = 1; row <= rowCount; row += 1) for (let column = 1; column <= columnCount; column += 1) {
    try {
      const cell = table.Cell(row, column);
      // A cell Range setter is the established WPS-safe operation for a new
      // table. Avoid Duplicate/Start/End round trips here; they are useful for
      // edits in existing tables but add substantial latency during insertion.
      const cellRange = input.tableIsNew ? wpsConnectorSafeGet(cell, "Range") : wpsConnectorWppCellRangeForText(cell);
      if (!cellRange) throw new Error("WPS Writer table cell range is not available.");
      cellRange.Text = matrix[row - 1][column - 1];
      writtenCells += 1;
    } catch (error) {
      errors.push({ row, column, message: error.message });
    }
  }
  if (errors.length) wpsConnectorFail("TABLE_INSERT_PARTIAL_FAILURE", "部分 WPS 文字表格单元格写入失败。", { errors: errors.slice(0, 20), errorCount: errors.length });
  const verification = wpsConnectorWppVerifyTableValueSamples(table, matrix, rowCount, columnCount);
  if (!verification.ok) wpsConnectorFail("TABLE_INSERT_READBACK_MISMATCH", "WPS 文字表格插入后读回内容与预期不一致。", { verification, fastPathError });
  return { writtenCells, writePath: "per-cell", fastPath: "per-cell", hostCallsSaved: 0, affectedCells: rowCount * columnCount, fallbackCellCount: rowCount * columnCount, verification, fallbackReason: fastPathError, durationMs: Date.now() - started, elapsedMs: Date.now() - started };
}

function wpsConnectorWppInsertTable(input = {}) {
  wpsConnectorApplyOperationScope(input);
  const app = wpsConnectorApp();
  const selection = app.Selection;
  const rows = wpsConnectorInteger(input.rowCount, "rowCount", 1);
  const cols = wpsConnectorInteger(input.columnCount, "columnCount", 1);
  let table = null;
  if (app.ActiveDocument?.Tables?.Add) table = app.ActiveDocument.Tables.Add(selection.Range, rows, cols);
  const values = input.values !== undefined ? wpsConnectorRequireMatrix(input.values, "values") : null;
  let write = null;
  if (table && values) {
    // A newly created WPS table is empty, so reading it back before writing
    // only doubles host calls. More importantly, never use the experimental
    // Row.Range.Text marker path for this user-facing operation.
    write = wpsConnectorWppWriteTableValues(table, values, rows, cols, { ...input, fastPath: "per-cell", skipOriginalRead: true, tableIsNew: true });
    if (input.headerRowBold) {
      try { table.Rows.Item(1).Range.Font.Bold = -1; } catch {}
    }
    const align = wpsConnectorWppAlignment(input.alignment);
    if (align !== undefined) {
      try { table.Range.ParagraphFormat.Alignment = align; } catch {}
    }
    if (input.border !== false) {
      try { table.Borders.Enable = 1; } catch {}
    }
  } else if (values) {
    const text = values.map((row) => row.join("\t")).join("\n");
    if (typeof selection.TypeText === "function") selection.TypeText(text);
    else selection.Text = text;
  }
  const resolved = table ? wpsConnectorWppResolveInsertedTable(table, Number(wpsConnectorMember(app.ActiveDocument?.Tables, "Count") || 0)) : null;
  const release = wpsConnectorWppReleaseAfterTable(table, input);
  const tables = app.ActiveDocument?.Tables;
  const tableIndex = resolved?.tableIndex || Number(wpsConnectorMember(tables, "Count") || 0) || undefined;
  return { host: "wpp", insertedTable: true, tableIndex, tableIndexResolution: resolved?.method || "count-fallback", tablePosition: resolved?.position || null, rowCount: rows, columnCount: cols, headerRowBold: Boolean(input.headerRowBold), border: input.border !== false, alignment: input.alignment || "", write, verification: write?.verification || null, release };
}

function wpsConnectorSetSelectionFont(options = {}) {
  const selection = wpsConnectorApp().Selection;
  const font = selection?.Font;
  if (!font) return;
  if (options.name) font.Name = options.name;
  if (options.size) font.Size = options.size;
  if (typeof options.bold === "boolean") font.Bold = options.bold ? -1 : 0;
  if (typeof options.italic === "boolean") font.Italic = options.italic ? -1 : 0;
}
function wpsConnectorSetParagraph(options = {}) {
  const selection = wpsConnectorApp().Selection;
  const pf = selection?.ParagraphFormat;
  if (!pf) return;
  if (options.alignment !== undefined) pf.Alignment = options.alignment;
  if (options.spaceBefore !== undefined) pf.SpaceBefore = options.spaceBefore;
  if (options.spaceAfter !== undefined) pf.SpaceAfter = options.spaceAfter;
  if (options.lineSpacing !== undefined) pf.LineSpacing = options.lineSpacing;
}
function wpsConnectorTypeFormattedText(text, font, paragraph) {
  const selection = wpsConnectorApp().Selection;
  wpsConnectorSetSelectionFont(font);
  wpsConnectorSetParagraph(paragraph);
  if (typeof selection.TypeText === "function") selection.TypeText(text);
  else selection.Text = text;
}

function wpsConnectorWppSaveDocument(input = {}) {
  const app = wpsConnectorApp();
  const document = app.ActiveDocument;
  if (!document) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer active document is not available.");
  const identity = wpsConnectorDocumentIdentity(app, "wpp");
  try {
    if (typeof document.Save === "function") document.Save();
    else wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer document Save API is not available.");
  } catch (error) {
    if (error?.code) throw error;
    wpsConnectorFail("SAVE_FAILED", "WPS Writer failed to save the active document.", { hostMessage: error.message, documentIdentity: identity });
  }
  let readbackVisibleText = null;
  if (input.readbackVisibleText === true || input.checksum === true) {
    const text = wpsConnectorWppReadDocumentText({ viewMode: "visibleOnly", maxLength: input.maxLength || 200000 }).text;
    readbackVisibleText = { length: text.length, checksum: wpsConnectorHash(text), preview: text.slice(0, 500) };
  }
  return { host: "wpp", saved: true, path: identity.fullPath || identity.path || identity.name || "", savedAt: new Date().toISOString(), documentIdentity: identity, readbackVisibleText };
}

function wpsConnectorWppInsertNewsArticle(input) {
  wpsConnectorApplyOperationScope(input);
  const title = String(input.title || "").trim();
  const subtitle = String(input.subtitle || "").trim();
  const body = String(input.body || "").trim();
  const sourceNote = String(input.sourceNote || "").trim();
  const normalFont = { name: "宋体", size: 12, bold: false, italic: false };
  const normalPara = { alignment: 0, spaceBefore: 0, spaceAfter: 6, lineSpacing: 18 };
  wpsConnectorTypeFormattedText(`${title}
`, { name: "黑体", size: 20, bold: true }, { alignment: 1, spaceBefore: 0, spaceAfter: 8, lineSpacing: 24 });
  if (subtitle) wpsConnectorTypeFormattedText(`${subtitle}
`, { name: "楷体", size: 12, bold: false }, { alignment: 1, spaceBefore: 0, spaceAfter: 10, lineSpacing: 18 });
  for (const paragraph of body.split(/\n\s*\n/).map((x) => x.trim()).filter(Boolean)) {
    const isSection = /^看点[一二三四五六七八九十]|^评论/.test(paragraph);
    wpsConnectorTypeFormattedText(`${paragraph}
`, isSection ? { name: "黑体", size: 13, bold: true } : normalFont, normalPara);
  }
  if (sourceNote) wpsConnectorTypeFormattedText(`
${sourceNote}
`, { name: "宋体", size: 10, italic: true }, { alignment: 0, spaceBefore: 4, spaceAfter: 0, lineSpacing: 15 });
  return { host: "wpp", inserted: true, titleLength: title.length, bodyLength: body.length };
}

function wpsConnectorWppExplicitParagraphs(input) {
  if(input.text!==undefined)wpsConnectorFail("PLAN_INVALID_TEXT","Use paragraphsJson or paragraphs, not text and paragraph arrays together.");
  let items=input.paragraphs;
  if(input.paragraphsJson!==undefined){
    if(items!==undefined||typeof input.paragraphsJson!=="string"||input.paragraphsJson.length>48000)wpsConnectorFail("PLAN_INVALID_TEXT","Provide exactly one paragraph array.");
    try{items=JSON.parse(input.paragraphsJson);}catch{wpsConnectorFail("PLAN_INVALID_TEXT","Invalid paragraphsJson.");}
  }
  if(!Array.isArray(items)||!items.length||items.length>100||items.some(v=>typeof v!=="string"||/[\r\n\x07\x0b\x0c\x13-\x15]/.test(v))||!items.join("\n").length||items.join("\n").length>8000)wpsConnectorFail("PLAN_INVALID_TEXT","Provide 1–100 paragraph strings, no embedded separators, at most 8000 characters.");
  return items;
}
function wpsConnectorWppPlainParagraphSnapshot(model) {
  const raw=model.raw,start=model.contentStart,end=Number(wpsConnectorMember(model.content,"End"));
  if(typeof raw!=="string"||!raw.endsWith("\r")||WPS_CONNECTOR_WPP_FAST_PATH_CONTROL.test(raw)||raw.includes("\n")||!Number.isFinite(end)||end-start!==raw.length)wpsConnectorFail("PLAN_PARAGRAPH_VERIFY_UNAVAILABLE","Cannot prove plain document body and native final paragraph mark.");
  const count=Number(wpsConnectorSafeGet(model.document.Paragraphs,"Count")),paragraphs=raw.slice(0,-1).split("\r");
  if(!Number.isInteger(count)||count!==paragraphs.length)wpsConnectorFail("PLAN_PARAGRAPH_VERIFY_UNAVAILABLE","Native paragraph count differs from body snapshot.");
  return {paragraphs,count,start,end};
}
function wpsConnectorWppInsertParagraphsAtAnchorVerified(input={}) {
  const started=Date.now(),plan=globalThis.ConnectorIncremental.verifiedAnchorParagraphPlan(input,"wpp");
  const snapshot=()=>{
    const model=wpsConnectorWppTextModel(),doc=model.document,track=wpsConnectorMember(doc,"TrackRevisions"),revisions=wpsConnectorMember(doc.Revisions,"Count"),tables=wpsConnectorMember(doc.Tables,"Count");
    if(![false,0].includes(track)||revisions!==0||tables!==0)wpsConnectorFail("PLAN_ANCHOR_UNVERIFIABLE","Native plain document with no tables or revisions required; nothing written.");
    const plain=wpsConnectorWppPlainParagraphSnapshot(model);
    if(plain.count>2000||model.raw.length>200000||plain.paragraphs.some(p=>/[\x00-\x08\x0a-\x1f]/.test(p)))wpsConnectorFail("PLAN_ANCHOR_UNVERIFIABLE","Plain body exceeds native snapshot limit or contains structural control characters; no write.");
    return {...plain,doc};
  };
  const before=snapshot(),anchor=before.paragraphs[plan.offset];
  if(anchor!==plan.expectedText)wpsConnectorFail("PLAN_ANCHOR_CHANGED","Exact native anchor index/text changed; nothing written.");
  const index=plan.index,doc=before.doc,range=doc.Paragraphs.Item(index)?.Range,start=wpsConnectorMember(range,"Start"),end=wpsConnectorMember(range,"End"),raw=wpsConnectorMember(range,"Text");
  const expectedStart=before.start+before.paragraphs.slice(0,plan.offset).reduce((n,p)=>n+p.length+1,0);
  if(start!==expectedStart||end!==expectedStart+anchor.length+1||raw!==anchor+"\r")wpsConnectorFail("PLAN_ANCHOR_UNVERIFIABLE","Native anchor bounds and terminal paragraph mark not proven; nothing written.");
  const terminal=plan.position==="after"&&index===before.count,position=plan.position==="before"?start:terminal?end-1:end;
  const mark=doc.Range(end-1,end);
  if(wpsConnectorMember(mark,"Start")!==end-1||wpsConnectorMember(mark,"End")!==end||wpsConnectorMember(mark,"Text")!=="\r")wpsConnectorFail("PLAN_ANCHOR_UNVERIFIABLE","Native paragraph separator not proven; no write.");
  const target=doc.Range(position,position),text=terminal?"\r"+plan.items.join("\r"):plan.items.join("\r")+"\r";
  if(wpsConnectorMember(target,"Start")!==position||wpsConnectorMember(target,"End")!==position||typeof target.InsertBefore!=="function")wpsConnectorFail("PLAN_ANCHOR_UNVERIFIABLE","Native empty absolute insertion range unavailable; no write.");
  const offset=plan.offset+(plan.position==="after"?1:0),expected=before.paragraphs.slice(0,offset).concat(plan.items,before.paragraphs.slice(offset));
  if(expected.length>2000||expected.join("\r").length+1>200000)wpsConnectorFail("PLAN_ANCHOR_UNVERIFIABLE","Expected body exceeds verification budget; no write.");
  try{
    target.InsertBefore(text);
    const actual=snapshot(),ok=actual.count===expected.length&&actual.paragraphs.every((p,i)=>p===expected[i]);
    return {host:"wpp",status:ok?"completed":"stopped",blocksOk:ok,verification:{ok,status:ok?"passed":"mismatch",anchorIndex:index,position:plan.position,paragraphsBefore:before.count,paragraphsAfter:actual.count,expectedInsertedParagraphs:plan.items.length,positionVerified:ok,originalParagraphSequencePreserved:ok,plainBodyNoTablesOrRevisions:true},timings:{totalMs:Date.now()-started},...(!ok?{failure:{code:"INSERT_POSITION_OR_PARAGRAPH_MISMATCH",possiblyApplied:true,replay:false,message:"Native paragraph sequence differs; inspect, never replay."}}:{})};
  }catch(e){return {host:"wpp",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown",positionVerified:false},failure:{code:"INSERT_VERIFY_UNAVAILABLE",possiblyApplied:true,replay:false,message:e.message},timings:{totalMs:Date.now()-started}};}
}
function wpsConnectorWppInsertIndependentParagraphs(input,started) {
  const items=wpsConnectorWppExplicitParagraphs(input),location=input.insertLocation;
  if(!["DocumentStart","DocumentEnd"].includes(location))wpsConnectorFail("PLAN_INVALID_LOCATION","Explicit paragraph arrays require DocumentStart or DocumentEnd.");
  const gate=wpsConnectorWppRequireVerifiableRevisionMode(input);
  if(gate.tracking||gate.revisionState?.revisionCount!==0)wpsConnectorFail("PLAN_PARAGRAPH_VERIFY_UNAVAILABLE","Independent paragraph insertion requires an untracked plain body.");
  const model=gate.readModel(),before=wpsConnectorWppPlainParagraphSnapshot(model);
  const empty=before.count===1&&before.paragraphs[0]==="",atEnd=location==="DocumentEnd";
  const expected=empty?items:atEnd?before.paragraphs.concat(items):items.concat(before.paragraphs);
  const index=atEnd?before.end-1:before.start;
  const insert=empty?items.join("\r"):atEnd?"\r"+items.join("\r"):items.join("\r")+"\r";
  const terminal= model.document.Range(before.end-1,before.end);
  if(String(wpsConnectorCall(terminal.Text))!=="\r")wpsConnectorFail("PLAN_PARAGRAPH_VERIFY_UNAVAILABLE","Native final boundary not proven; nothing written.");
  const target=model.document.Range(index,index);
  if(!target||Number(wpsConnectorMember(target,"Start"))!==index||Number(wpsConnectorMember(target,"End"))!==index||typeof target.InsertBefore!=="function")wpsConnectorFail("PLAN_PARAGRAPH_VERIFY_UNAVAILABLE","Native absolute insertion range unavailable; nothing written.");
  try {
    target.InsertBefore(insert);
    const actual=wpsConnectorWppPlainParagraphSnapshot(gate.readModel());
    const ok=actual.count===expected.length&&actual.paragraphs.every((x,i)=>x===expected[i]);
    return {host:"wpp",executionMode:"incremental",status:ok?"completed":"stopped",blocksOk:ok,insertedLength:insert.length,resolvedLocation:location==="DocumentEnd"?"documentEnd":"documentStart",timings:{totalMs:Date.now()-started},verification:{ok,status:ok?"passed":"mismatch",paragraphsBefore:before.count,paragraphsAfter:actual.count,expectedInsertedParagraphs:items.length,expectedParagraphsAfter:expected.length,positionVerified:ok,originalParagraphSequencePreserved:ok,emptyDocumentStubNormalized:empty},...(!ok?{failure:{code:"INSERT_POSITION_OR_PARAGRAPH_MISMATCH",possiblyApplied:true,message:"Inspect affected document, never replay the insertion."}}:{})};
  }catch(e){return {host:"wpp",executionMode:"incremental",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown",paragraphsBefore:before.count,positionVerified:false},failure:{code:"INSERT_VERIFY_UNAVAILABLE",possiblyApplied:true,message:e.message},timings:{totalMs:Date.now()-started}};}
}
function wpsConnectorWppInsertText(input) {
  const started=Date.now();
  if (input.executionMode === "incremental") {
    if(input.paragraphsJson!==undefined||input.paragraphs!==undefined||["DocumentStart","DocumentEnd"].includes(input.insertLocation)){
      if(input.operationScope?.mode==="selection")wpsConnectorFail("PLAN_SCOPE_MISMATCH","Absolute document insertion requires document scope, not selection.");
      return wpsConnectorWppInsertIndependentParagraphs(input,started);
    }
    wpsConnectorApplyOperationScope(input);
    const text=String(input.text||"");
    if(!text.length||text.length>8000)wpsConnectorFail("PLAN_INVALID_TEXT","Verified insertion supports 1–8000 characters.");
    const gate=wpsConnectorWppRequireVerifiableRevisionMode(input),before=gate.readModel();
    const sel=wpsConnectorWppSelectionRange();
    const start=Number(wpsConnectorMember(sel,"Start")),end=Number(wpsConnectorMember(sel,"End"));
    if(!Number.isFinite(start)||!Number.isFinite(end)||start>end)wpsConnectorFail("PLAN_SELECTION_UNAVAILABLE","Cannot confirm insertion point.");
    const contentStart=Number(wpsConnectorSafeGet(before.content,"Start")||0);
    const normalizedStart=wpsConnectorWppNormalizeRangeText(wpsConnectorCall(before.document.Range(contentStart,start).Text)).length;
    const selected=start===end?"":wpsConnectorWppNormalizeRangeText(wpsConnectorCall(sel.Text));
    if(start!==end&&(typeof input.expectedSelection!=="string"||wpsConnectorWppNormalizeRangeText(input.expectedSelection)!==selected))wpsConnectorFail("PLAN_SELECTION_CHANGED","Nonempty selection requires an exact expectedSelection. Nothing was written.");
    const expected=before.text.slice(0,normalizedStart)+wpsConnectorWppNormalizeRangeText(text)+before.text.slice(normalizedStart+selected.length);
    const app=wpsConnectorApp(),selection=app.Selection;
    if(typeof selection.TypeText==="function")selection.TypeText(text);else selection.Text=text;
    try {
      const actual=gate.readModel().text,ok=actual===expected;
      return {host:"wpp",executionMode:"incremental",status:ok?"completed":"stopped",insertedLength:text.length,blocksOk:ok,timings:{totalMs:Date.now()-started},verification:{ok,status:ok?"passed":"mismatch",expectedLength:expected.length,actualLength:actual.length},...(!ok?{failure:{code:"INSERT_VERIFY_MISMATCH",possiblyApplied:true,message:"Read back the affected selection; do not repeat the insertion."}}:{})};
    } catch(e) {return {host:"wpp",executionMode:"incremental",status:"stopped",blocksOk:false,verification:{ok:false,status:"unknown"},failure:{code:"INSERT_VERIFY_UNAVAILABLE",possiblyApplied:true,message:e.message}};}
  }
  if(input.paragraphsJson!==undefined||input.paragraphs!==undefined||input.insertLocation!==undefined)wpsConnectorFail("PLAN_INCREMENTAL_REQUIRED","Explicit document-boundary paragraphs require incremental mode.");
  wpsConnectorApplyOperationScope(input);
  const app = wpsConnectorApp();
  const selection = app.Selection;
  if (typeof selection.TypeText === "function") selection.TypeText(input.text);
  else selection.Text = input.text;
  return { host: "wpp", insertedLength: String(input.text || "").length };
}
function wpsConnectorGetUrlPath() {
  let value = document.location.toString();
  value = decodeURI(value);
  if (value.includes("/")) value = value.substring(0, value.lastIndexOf("/"));
  return value;
}
function OnAddinLoad(ribbonUI) {
  try {
    const app = wpsConnectorApp();
    if (typeof app.ribbonUI !== "object") app.ribbonUI = ribbonUI;
  } catch (error) {
    console.error(error);
  }
  wpsConnectorScheduleAutoStart();
  return true;
}
function wpsConnectorNotifyPaneView(view) {
  if (typeof window === "undefined") return;
  window.wpsConnectorPaneView = view;
  window.dispatchEvent?.(new CustomEvent("wpsConnectorViewChanged", { detail: { view } }));
}
function wpsConnectorPublishPaneView(sessionId, view) {
  if (!sessionId) return;
  wpsConnectorRequest(`/api/sessions/${encodeURIComponent(sessionId)}/pane-view`, {
    method: "POST",
    body: JSON.stringify({ view }),
  }).catch(console.error);
}
function wpsConnectorNormalizePaneView(input = "connector") {
  const raw = typeof input === "string" ? input : input?.view;
  const root = wpsConnectorGlobalObject();
  return root.ConnectorSuiteUI?.resolveView(raw, "WPS")
    || (raw === "agent" ? "agent" : raw === "sync" ? "sync" : raw === "table-format" ? "table-format" : "connector");
}
async function wpsConnectorOpenPane(input = "connector") {
  const view = wpsConnectorNormalizePaneView(input);
  const app = wpsConnectorApp();
  let scope = wpsConnectorScope();
  if (wpsConnectorSessionId !== scope.sessionId || wpsConnectorCurrentDocumentKey !== scope.documentKey) {
    await wpsConnectorRegister();
    scope = wpsConnectorScope();
  }
  const docKey = encodeURIComponent(`${scope.documentKey}`);
  const key = `wps_connector_taskpane_id_${docKey}`;
  const taskpaneUrl = `${wpsConnectorGetUrlPath()}/pane.html?doc=${docKey}&session=${encodeURIComponent(scope.sessionId)}&host=${encodeURIComponent(scope.host)}&view=${encodeURIComponent(view)}&t=${Date.now()}`;
  wpsConnectorPublishPaneView(scope.sessionId, view);
  let taskpaneId = null;
  try { taskpaneId = app.PluginStorage && app.PluginStorage.getItem(key); } catch {}
  let taskpane = null;
  if (taskpaneId) {
    try {
      taskpane = app.GetTaskPane(taskpaneId);
    } catch (error) {
      console.warn("[wps-connector] Stored task pane is stale; creating a replacement.", error);
      try { app.PluginStorage?.removeItem?.(key); } catch {}
    }
  }
  if (!taskpane) {
    const taskpane = app.CreateTaskPane(taskpaneUrl);
    if (app.PluginStorage) app.PluginStorage.setItem(key, taskpane.ID);
    taskpane.Visible = true;
    wpsConnectorNotifyPaneView(view);
    return { opened: true, taskpaneId: taskpane.ID, url: taskpaneUrl };
  }
  try {
    taskpane.Url = taskpaneUrl;
  } catch (error) {
    console.warn("[wps-connector] Stored task pane rejected navigation; recreating it.", error);
    try { taskpane.Delete?.(); } catch {}
    try { app.PluginStorage?.removeItem?.(key); } catch {}
    const replacement = app.CreateTaskPane(taskpaneUrl);
    if (app.PluginStorage) app.PluginStorage.setItem(key, replacement.ID);
    replacement.Visible = true;
    wpsConnectorNotifyPaneView(view);
    return { opened: true, taskpaneId: replacement.ID, url: taskpaneUrl, recreated: true };
  }
  taskpane.Visible = true;
  wpsConnectorNotifyPaneView(view);
  return { opened: true, taskpaneId, url: taskpaneUrl };
}
function wpsConnectorControlId(control) {
  if (typeof control === "string") return control.trim();
  const candidates = [
    control?.Id,
    control?.id,
    control?.ID,
    control?.getId,
    control?.getID,
    control?.getControlId,
  ];
  for (const candidate of candidates) {
    try {
      const value = typeof candidate === "function" ? candidate.call(control) : candidate;
      if (value !== undefined && value !== null && String(value).trim()) return String(value).trim();
    } catch {}
  }
  return "";
}
function OnAction(control) {
  const id = wpsConnectorControlId(control);
  const view = id === "btnShowDshConnectorPane" || id === "btnShowConnectorPane" || id === "wpsConnectorPaneButton"
    ? "connector"
    : id === "btnShowAgentChat"
      ? "agent"
      : id === "btnShowTableSync"
        ? "sync"
        : id === "btnShowTableFormat"
          ? "table-format"
        : "";
  if (!view) {
    console.warn("[wps-connector] Ignored unknown Ribbon action:", id || control);
    return true;
  }
  wpsConnectorStart()
    .then(() => wpsConnectorOpenPane(view))
    .catch((error) => console.error("[wps-connector] Ribbon action failed:", error));
  return true;
}
function OnGetEnabled() { return true; }
function OnGetVisible() { return true; }
function GetImage(control) {
  const id = wpsConnectorControlId(control);
  if (id === "btnShowAgentChat") return "images/agent.svg";
  if (id === "btnShowTableSync") return "images/connector.svg";
  if (id === "btnShowDshConnectorPane" || id === "btnShowConnectorPane" || id === "wpsConnectorPaneButton") return "images/connector.svg";
  return "images/connector.svg";
}
const WPS_CONNECTOR_TOOL_HANDLERS = Object.assign(Object.create(null), {
  "et.read_selection": (input) => wpsConnectorEtSelection(input),
  "et.select_range": (input) => wpsConnectorEtSelectRange(input),
  "et.inspect_sheet_overlays": (input) => wpsConnectorEtSheetOverlays(input),
  "et.delete_sheet_overlays": (input) => wpsConnectorEtDeleteSheetOverlays(input),
  "et.list_worksheets": (input) => wpsConnectorEtListWorksheets(input),
  "et.add_worksheet": (input) => wpsConnectorEtAddWorksheet(input),
  "et.set_gridlines": (input) => wpsConnectorEtSetGridlines(input),
  "et.set_worksheet_visibility": (input) => wpsConnectorEtSetWorksheetVisibility(input),
  "et.rename_worksheet": (input) => wpsConnectorEtRenameWorksheet(input),
  "et.rename_worksheet_verified": (input) => wpsConnectorEtRenameWorksheetVerified(input),
  "et.delete_worksheet": (input) => wpsConnectorEtDeleteWorksheet(input),
  "et.read_range": (input) => wpsConnectorEtReadRange(input),
  "et.read_used_range": (input) => wpsConnectorEtReadUsedRange(input),
  "et.write_range": (input) => wpsConnectorEtWriteRange(input),
  "et.format_range": (input) => wpsConnectorEtFormatRange(input),
  "et.format_range_batch": (input) => wpsConnectorEtFormatRangeBatch(input),
  "et.merge_cells_verified": (input) => wpsConnectorEtMergeVerified(input,true),
  "et.unmerge_cells_verified": (input) => wpsConnectorEtMergeVerified(input,false),
  "et.merge_cells": (input) => wpsConnectorEtMergeCells(input),
  "et.unmerge_cells": (input) => wpsConnectorEtUnmergeCells(input),
  "et.read_merged_cells": (input) => wpsConnectorEtReadMergedCells(input),
  "et.clear_range": (input) => wpsConnectorEtClearRange(input),
  "et.insert_range": (input) => wpsConnectorEtInsertRange(input),
  "et.insert_columns_verified": (input) => wpsConnectorEtInsertColumnsVerified(input),
  "et.delete_range": (input) => wpsConnectorEtDeleteRange(input),
  "et.row_outline_verified": (input) => wpsConnectorEtRowOutlineVerified(input),
  "et.group_rows": (input) => wpsConnectorEtApplyRowOutline(input, "group"),
  "et.ungroup_rows": (input) => wpsConnectorEtApplyRowOutline(input, "ungroup"),
  "et.read_row_outline": (input) => wpsConnectorEtReadRowOutline(input),
  "et.find_cells": (input) => wpsConnectorEtFindCells(input),
  "et.read_format_sample": (input) => wpsConnectorEtReadFormatSample(input),
  "et.verify_range": (input) => wpsConnectorEtVerifyRange(input),
  "et.write_blocks": (input) => wpsConnectorEtWriteBlocks(input),
  "et.save_workbook": (input) => wpsConnectorEtSaveWorkbook(input),
  "et.create_chart": (input) => wpsConnectorEtCreateChart(input),
  "et.create_chart_verified": (input) => wpsConnectorEtCreateChartVerified(input),
  "et.list_charts_verified": (input) => wpsConnectorEtListChartsVerified(input),
  "et.insert_picture_verified": (input) => wpsConnectorEtPictureVerified(input,true),
  "et.format_picture_verified": (input) => wpsConnectorEtPictureVerified(input,false),
  "et.read_pictures_verified": (input) => wpsConnectorEtReadPicturesVerified(input),
  "et.insert_picture": (input) => wpsConnectorEtInsertPicture(input),
  "et.insert_shape_verified": (input) => wpsConnectorEtInsertShapeVerified(input),
  "et.insert_shape": (input) => wpsConnectorEtInsertShape(input),
  "et.freeze_panes": (input) => wpsConnectorEtFreezePanes(input),
  "et.freeze_panes_verified": (input) => wpsConnectorEtFreezePanesVerified(input),
  "et.set_tab_color": (input) => wpsConnectorEtSetTabColor(input),
  "et.set_tab_color_verified": (input) => wpsConnectorEtSetTabColorVerified(input),
  "wpp.read_selection": (input) => wpsConnectorWppSelection(input),
  "wpp.read_document_identity": (input) => wpsConnectorWppDocumentIdentity(input),
  "wpp.read_document_text": (input) => wpsConnectorWppReadDocumentText(input),
  "wpp.select_range": (input) => wpsConnectorWppSelectRange(input),
  "wpp.navigate_verified": (input) => wpsConnectorWppNavigateVerified(input),
  "wpp.select_paragraph": (input) => wpsConnectorWppSelectParagraph(input),
  "wpp.select_current_paragraph": (input) => wpsConnectorWppSelectCurrentParagraph(input),
  "wpp.get_selection_range": (input) => wpsConnectorWppGetSelectionRange(input),
  "wpp.list_paragraphs": (input) => wpsConnectorWppListParagraphs(input),
  "wpp.get_paragraph_range": (input) => wpsConnectorWppGetParagraphRange(input),
  "wpp.find_block": (input) => wpsConnectorWppFindBlock(input),
  "wpp.find_text": (input) => wpsConnectorWppFindText(input),
  "wpp.replace_text": (input) => wpsConnectorWppReplaceText(input),
  "wpp.replace_text_batch": (input) => wpsConnectorWppReplaceTextBatch(input),
  "wpp.replace_between_anchors": (input) => wpsConnectorWppReplaceBetweenAnchors(input),
  "wpp.replace_paragraph": (input) => wpsConnectorWppReplaceParagraph(input),
  "wpp.replace_current_paragraph": (input) => wpsConnectorWppReplaceCurrentParagraph(input),
  "wpp.replace_block": (input) => wpsConnectorWppReplaceBlock(input),
  "wpp.insert_paragraphs_at_anchor_verified": (input) => wpsConnectorWppInsertParagraphsAtAnchorVerified(input),
  "wpp.insert_after_paragraph": (input) => wpsConnectorWppInsertTextAtParagraph(input, "after"),
  "wpp.insert_before_paragraph": (input) => wpsConnectorWppInsertTextAtParagraph(input, "before"),
  "wpp.insert_table_after_paragraph": (input) => wpsConnectorWppInsertTableAtParagraph(input, "after"),
  "wpp.insert_table_before_paragraph": (input) => wpsConnectorWppInsertTableAtParagraph(input, "before"),
  "wpp.read_format": (input) => wpsConnectorWppReadFormat(input),
  "wpp.read_text_format": (input) => wpsConnectorWppReadTextFormat(input),
  "wpp.apply_text_format": (input) => wpsConnectorWppApplyTextFormat(input),
  "wpp.read_paragraph_format": (input) => wpsConnectorWppReadParagraphFormat(input),
  "wpp.apply_paragraph_format_by_indexes": (input) => wpsConnectorWppApplyParagraphFormatByIndexes(input),
  "wpp.format_paragraphs_verified": (input) => wpsConnectorWppFormatParagraphsVerified(input),
  "wpp.format_text_ranges_verified": (input) => wpsConnectorWppFormatTextRangesVerified(input),
  "wpp.format_digit_font_verified": (input) => wpsConnectorWppFormatDigitFontVerified(input),
  "wpp.insert_table_verified": (input) => wpsConnectorWppInsertTableVerified(input),
  "wpp.format_table_cells_verified": (input) => wpsConnectorWppFormatTableCellsVerified(input),
  "wpp.inspect_table_widths_verified": (input) => wpsConnectorWppInspectTableWidthsVerified(input),
  "wpp.set_table_alignment_verified": (input) => wpsConnectorWppSetTableAlignmentVerified(input),
  "wpp.repair_table_widths_verified": (input) => wpsConnectorWppRepairTableWidthsVerified(input),
  "wpp.format_table_verified": (input) => wpsConnectorWppFormatTableVerified(input),
  "wpp.copy_paragraph_format": (input) => wpsConnectorWppCopyParagraphFormat(input),
  "wpp.copy_selected_paragraph_format_to_indexes": (input) => wpsConnectorWppCopySelectedParagraphFormatToIndexes(input),
  "wpp.compare_paragraph_format": (input) => wpsConnectorWppCompareParagraphFormat(input),
  "wpp.list_tables": (input) => wpsConnectorWppListTables(input),
  "wpp.select_table": (input) => wpsConnectorWppSelectTable(input),
  "wpp.replace_table_values": (input) => wpsConnectorWppReplaceTableValues(input),
  "wpp.replace_table_values_verified": (input) => wpsConnectorWppReplaceTableValuesVerified(input),
  "wpp.insert_table_axes_verified": (input) => wpsConnectorWppInsertTableAxesVerified(input),
  "wpp.insert_table_at_anchor_verified": (input) => wpsConnectorWppInsertTableAtAnchorVerified(input),
  "wpp.ensure_table_sync_anchor": (input) => wpsConnectorWppEnsureTableSyncAnchor(input),
  "wpp.resolve_table_sync_anchor": (input) => wpsConnectorWppResolveTableSyncAnchor(input),
  "wpp.read_table": (input) => wpsConnectorWppReadTable(input),
  "wpp.read_table_cell": (input) => wpsConnectorWppReadTableCell(input),
  "wpp.write_table_cell": (input) => wpsConnectorWppWriteTableCell(input),
  "wpp.insert_table_rows": (input) => wpsConnectorWppInsertTableRows(input),
  "wpp.delete_table_rows": (input) => wpsConnectorWppDeleteTableRows(input),
  "wpp.insert_table_columns": (input) => wpsConnectorWppInsertTableColumns(input),
  "wpp.delete_table_columns": (input) => wpsConnectorWppDeleteTableColumns(input),
  "wpp.merge_table_cells_verified": (input) => wpsConnectorWppMergeTableVerified(input,true),
  "wpp.unmerge_table_cells_verified": (input) => wpsConnectorWppMergeTableVerified(input,false),
  "wpp.merge_table_cells": (input) => wpsConnectorWppMergeTableCells(input),
  "wpp.format_table": (input) => wpsConnectorWppFormatTable(input),
  "wpp.format_table_range": (input) => wpsConnectorWppFormatTableRange(input),
  "wpp.format_table_rows": (input) => wpsConnectorWppFormatTableRows(input),
  "wpp.format_table_columns": (input) => wpsConnectorWppFormatTableColumns(input),
  "wpp.read_table_format_sample": (input) => wpsConnectorWppReadTableFormatSample(input),
  "wpp.read_table_format_range": (input) => wpsConnectorWppReadTableFormatRange(input),
  "wpp.read_table_structure": (input) => wpsConnectorWppReadTableStructure(input),
  "wpp.read_table_cell_styles": (input) => wpsConnectorWppReadTableCellStyles(input),
  "wpp.read_table_format": (input) => wpsConnectorWppReadTableFormat(input),
  "wpp.capture_table_format": (input) => wpsConnectorWppCaptureTableFormat(input),
  "wpp.apply_table_format": (input) => wpsConnectorWppApplyTableFormat(input),
  "wpp.copy_table_style": (input) => wpsConnectorWppCopyTableStyle(input),
  "wpp.duplicate_table_appearance": (input) => wpsConnectorWppDuplicateTableAppearance(input),
  "wpp.insert_table_with_layout": (input) => wpsConnectorWppInsertTableWithLayout(input),
  "wpp.reset_table_layout": (input) => wpsConnectorWppResetTableLayout(input),
  "wpp.read_cell_format": (input) => wpsConnectorWppReadCellFormat(input),
  "wpp.apply_cell_format": (input) => wpsConnectorWppApplyCellFormat(input),
  "wpp.read_row_heights": (input) => wpsConnectorWppReadRowHeights(input),
  "wpp.set_row_heights": (input) => wpsConnectorWppSetRowHeights(input),
  "wpp.read_column_widths": (input) => wpsConnectorWppReadColumnWidths(input),
  "wpp.set_column_widths": (input) => wpsConnectorWppSetColumnWidths(input),
  "wpp.read_merged_cells": (input) => wpsConnectorWppReadMergedCells(input),
  "wpp.apply_merged_cells": (input) => wpsConnectorWppApplyMergedCells(input),
  "wpp.unmerge_table_cells": (input) => wpsConnectorWppUnmergeTableCells(input),
  "wpp.insert_image": (input) => wpsConnectorWppInsertImage(input),
  "wpp.insert_image_verified": (input) => wpsConnectorWppInsertImageVerified(input),
  "wpp.read_images_verified": () => wpsConnectorWppReadImagesVerified(),
  "wpp.format_image_verified": (input) => wpsConnectorWppFormatImageVerified(input),
  "wpp.read_images": (input) => wpsConnectorWppReadImages(input),
  "wpp.format_image": (input) => wpsConnectorWppFormatImage(input),
  "wpp.delete_image": (input) => wpsConnectorWppDeleteImage(input),
  "wpp.add_comment": (input) => wpsConnectorWppAddComment(input),
  "wpp.add_comment_by_text": (input) => wpsConnectorWppAddCommentByText(input),
  "wpp.add_comments_batch": (input) => wpsConnectorWppAddCommentsBatch(input),
  "wpp.add_comments_verified": (input) => wpsConnectorWppAddCommentsVerified(input),
  "wpp.read_comments": (input) => wpsConnectorWppReadComments(input),
  "wpp.delete_comment": (input) => wpsConnectorWppDeleteComment(input),
  "wpp.set_track_changes": (input) => wpsConnectorWppSetTrackChanges(input),
  "wpp.read_revisions": (input) => wpsConnectorWppReadRevisions(input),
  "wpp.accept_revision": (input) => wpsConnectorWppAcceptRevision(input),
  "wpp.reject_revision": (input) => wpsConnectorWppRejectRevision(input),
  "wpp.accept_all_revisions": (input) => wpsConnectorWppAcceptAllRevisions(input),
  "wpp.reject_all_revisions": (input) => wpsConnectorWppRejectAllRevisions(input),
  "wpp.list_styles": (input) => wpsConnectorWppListStyles(input),
  "wpp.apply_style_verified": (input) => wpsConnectorWppApplyStyleVerified(input),
  "wpp.apply_style": (input) => wpsConnectorWppApplyStyle(input),
  "wpp.insert_page_break": (input) => wpsConnectorWppInsertPageBreak(input),
  "wpp.insert_paragraph_break": (input) => wpsConnectorWppInsertParagraphBreak(input),
  "wpp.delete_extra_blank_paragraphs": (input) => wpsConnectorWppDeleteExtraBlankParagraphs(input),
  "wpp.save_document": (input) => wpsConnectorWppSaveDocument(input),
  "wpp.insert_text": (input) => wpsConnectorWppInsertText(input),
  "wpp.insert_news_article": (input) => wpsConnectorWppInsertNewsArticle(input),
  "wpp.format_selection": (input) => wpsConnectorWppFormatSelection(input),
  "wpp.set_paragraph": (input) => wpsConnectorWppSetParagraph(input),
  "wpp.insert_table": (input) => wpsConnectorWppInsertTable(input),
  "wps.open_pane": (input) => wpsConnectorOpenPane(input),
});

// P0-1 写入安全门禁：写入/格式化/清除类 et 工具必须显式给出 sheetName（fail-closed），
// 绝不静默回退到活动表。批量工具（write_blocks 的 blocks[]、format_range_batch 的 items[]）
// 顶层 sheetName 非空、或每个 block/item 各自带非空 sheetName 即放行。
// 本校验放在派发入口 wpsConnectorExecute，命中即抛错、零副作用；
// 不动底层函数的缺省行为（既有测试直接调用底层函数且不带 sheetName，必须继续通过）。
const WPS_CONNECTOR_ET_SHEET_NAME_REQUIRED_TOOLS = new Set([
  "et.write_range",
  "et.write_blocks",
  "et.format_range",
  "et.format_range_batch",
  "et.clear_range",
  "et.merge_cells_verified",
  "et.unmerge_cells_verified",
  "et.merge_cells",
  "et.unmerge_cells",
  "et.insert_range",
  "et.delete_range",
  "et.row_outline_verified",
  "et.group_rows",
  "et.ungroup_rows",
  "et.insert_picture",
  "et.insert_shape",
  "et.create_chart",
  "et.delete_sheet_overlays",
  "et.set_tab_color",
]);
function wpsConnectorEtSheetNameGate(tool, input) {
  if (!WPS_CONNECTOR_ET_SHEET_NAME_REQUIRED_TOOLS.has(tool)) return;
  const isSheetName = (value) => typeof value === "string" && value.trim() !== "";
  const missing = [];
  if (tool === "et.write_blocks") {
    const blocks = Array.isArray(input.blocks) ? input.blocks : [];
    if (isSheetName(input.sheetName)) return;
    if (!blocks.length) {
      missing.push({ kind: "input", field: "sheetName" });
    } else {
      blocks.forEach((block, index) => {
        if (!block || !isSheetName(block.sheetName)) missing.push({ kind: "block", index });
      });
    }
  } else if (tool === "et.format_range_batch") {
    const items = Array.isArray(input.items) ? input.items : [];
    if (isSheetName(input.sheetName)) return;
    if (!items.length) {
      missing.push({ kind: "input", field: "sheetName" });
    } else {
      items.forEach((item, index) => {
        if (!item || !isSheetName(item.sheetName)) missing.push({ kind: "item", index });
      });
    }
  } else if (!isSheetName(input.sheetName)) {
    missing.push({ kind: "input", field: "sheetName" });
  }
  if (!missing.length) return;
  // 只有确定要拒绝时才探测宿主，探测失败不掩盖 gate 本身的拒绝。
  let activeSheetName = "";
  let availableSheets = [];
  try {
    const app = wpsConnectorApp();
    activeSheetName = String(wpsConnectorMember(wpsConnectorMember(app, "ActiveSheet"), "Name") || "");
    availableSheets = wpsConnectorWorksheetNames(wpsConnectorWorksheets(app));
  } catch {}
  wpsConnectorFail(
    "ET_SHEET_NAME_REQUIRED",
    `${tool} 是写入/格式化/清除类操作，必须显式传入 sheetName；当前不会静默回退到活动表${activeSheetName ? `（当前活动表：${activeSheetName}）` : ""}。请在 input（或批量工具的每个 block/item）里明确指定目标工作表。`,
    { tool, activeSheetName, availableSheets, missing },
  );
}
function wpsConnectorBoundedExternalReadGuard(tool,input){
  if(input.__externalBoundedRead!==true)return;
  const fail=(message)=>wpsConnectorFail("READ_BUDGET_EXCEEDED",message,{possiblyApplied:false});
  if(tool.startsWith("et.")){
    const sheet=wpsConnectorSheet(input);
    if(wpsConnectorMember(sheet,"Name")!==input.sheetName)fail("Exact native worksheet identity unavailable.");
    if(tool==="et.inspect_sheet_overlays"){
      for(const property of ["Shapes","Comments"]){const c=wpsConnectorMember(sheet,property),n=wpsConnectorMember(c,"Count");if(c&&(!Number.isInteger(n)||n>500))fail("Native overlay collection exceeds bounded read limit.");}
    }
    return;
  }
  if(!tool.startsWith("wpp."))return;
  const doc=wpsConnectorApp().ActiveDocument;if(!doc)fail("Native document missing.");
  if(input.tableIndex!==undefined){
    const {table}=wpsConnectorWppTable(input),size=wpsConnectorWppTableSize(table);
    if(!Number.isInteger(size.rowCount)||!Number.isInteger(size.columnCount)||size.rowCount<1||size.columnCount<1||size.rowCount>200||size.columnCount>50||size.rowCount*size.columnCount>1000)fail("Native table exceeds external read budget, use a bounded supported document.");
    if(["wpp.read_table_format","wpp.read_table_cell_styles","wpp.read_table_format_range"].includes(tool)&&!input.summaryOnly&&!input.cells&&!input.startRow&&size.rowCount*size.columnCount>200)fail("Full format read exceeds 200 cells; specify an explicit sample/rectangle.");
  }
  if(tool==="wpp.read_comments"||tool==="wpp.read_revisions"){const name=tool.endsWith("comments")?"Comments":"Revisions",n=wpsConnectorMember(wpsConnectorMember(doc,name),"Count");if(!Number.isInteger(n)||n<0||n>200)fail("Native review collection unavailable or exceeds 200.");}
  if(tool==="wpp.find_block"||tool==="wpp.compare_paragraph_format"){
    const count=wpsConnectorMember(doc.Paragraphs,"Count"),raw=wpsConnectorMember(doc.Content,"Text");if(!Number.isInteger(count)||count>2000||typeof raw!=="string"||raw.length>200000)fail("Native document search/compare exceeds external read budget.");
  }
}
async function wpsConnectorExecute(command) {
  const handler = WPS_CONNECTOR_TOOL_HANDLERS[command.toolName];
  const input = command.input || {};
  wpsConnectorEtSheetNameGate(command.toolName, input);
  wpsConnectorBoundedExternalReadGuard(command.toolName,input);
  if (input.executionMode === "incremental" && command.toolName === "wpp.replace_text_batch") {
    const engine = globalThis.ConnectorIncremental;
    if (!engine) wpsConnectorFail("PLAN_RUNTIME_MISSING", "Incremental runtime not loaded; reopen the add-in.");
    const target = command.target || input.__wpsConnectorTarget;
    const guard = () => {
      const scope = wpsConnectorScope();
      if (!target?.documentKey || scope.host !== "wpp" || scope.documentKey !== target.documentKey)
        wpsConnectorFail("COMMAND_TARGET_MISMATCH", "Active WPS document changed; stopped.");
    };
    return engine.executeText({ input, host: "wpp", guard, onProgress: p=>{engine.report(p);command.__incrementalProgressReporter?.(p);},
      budgetMs:42000,
      preflight: (items,deadline) => wpsConnectorWppIncrementalPreflight(input,items,guard,deadline),
      apply: (item,snapshot,count) => wpsConnectorWppReplaceTextBatch({ ...input, items:[item], verifyAfterBatch:true }, { expectedSnapshot:snapshot, expectedCount:count }),
      applyGroup: (items,snapshot,counts) => wpsConnectorWppReplaceTextBatch({...input,items,verifyAfterBatch:true},{expectedSnapshot:snapshot,expectedCounts:counts}),
    });
  }
  if (input.executionMode === "incremental" && command.toolName === "et.write_blocks") {
    const engine = globalThis.ConnectorIncremental;
    if (!engine) wpsConnectorFail("PLAN_RUNTIME_MISSING", "Incremental runtime not loaded; reopen the add-in.");
    const target = command.target || input.__wpsConnectorTarget;
    const guard = () => {
      const scope = wpsConnectorScope();
      if (!target?.documentKey || scope.host !== "et" || scope.documentKey !== target.documentKey) wpsConnectorFail("COMMAND_TARGET_MISMATCH", "Active WPS workbook changed; stopped without switching documents.");
    };
    const normalized = { ...input, forceText: undefined, blocks: wpsConnectorEtNormalizeBlocks(input) };
    const batchYield=engine.createNativeBatchYield();
    return engine.execute({
      input: normalized, host: "et", guard, preflightChunked:true, preflightBudgetMs:40000, yieldStep:batchYield, budgetMs:normalized.blocks.every(wpsConnectorEtIsAxisOnly)?40000:undefined, onProgress: p=>{engine.report(p);command.__incrementalProgressReporter?.(p);},
      preflight: (blocks,stage) => {
        if(blocks.length===1&&wpsConnectorEtIsAxisOnly(blocks[0]))return wpsConnectorEtAxisCheckpoint(blocks[0],undefined,stage,guard);
        const r = wpsConnectorEtWriteBlocksVerified({ ...normalized, blocks, continueOnError:false, overwriteConfirmed:false, treatLeadingEqualsAsFormula:false, verifyAfterBatch: true }, { preflightOnly: true, progress:stage });
        return r.ok ? r : { ok: false, failure: r.results?.find(x => x.error && !x.skipped)?.error || r.results?.[0]?.error };
      },
      apply: (block, snapshot,stage) => wpsConnectorEtIsAxisOnly(block)?wpsConnectorEtAxisCheckpoint(block,snapshot,stage,guard):wpsConnectorEtWriteBlocksVerified({ ...normalized, blocks: [block], continueOnError:false, overwriteConfirmed:false, treatLeadingEqualsAsFormula:false, verifyAfterBatch: true }, { expectedSnapshots: [snapshot] }),
      finalCheck: async (blocks, assertTarget) => {
        const failures=[];
        await assertTarget();
        let recalculated=0;
        const checkedSheets=new Set();
        for (const b of blocks) {
          await batchYield(); await assertTarget();
          const scope=wpsConnectorRange({sheetName:b.sheetName,address:b.address});
          if(!checkedSheets.has(b.sheetName)){
            try { if(typeof scope.sheet.Calculate==="function"){scope.sheet.Calculate();checkedSheets.add(b.sheetName);recalculated++;} }catch{}
          }
          if(!checkedSheets.has(b.sheetName))try{if(typeof scope.range.Calculate==="function"){scope.range.Calculate();recalculated++;}}catch{}
          const r=wpsConnectorEtVerifyRange({sheetName:b.sheetName,address:b.address});
          if (!r.ok) failures.push({sheetName:b.sheetName,address:b.address,formulaErrorCount:r.formulaErrorCount,complete:r.formulaErrorScan?.complete===true,errors:r.formulaErrors?.slice(0,10)});
          const {range}=wpsConnectorRange({sheetName:b.sheetName,address:b.address});
          const values=wpsConnectorNormalizeValues(wpsConnectorMember(range,"Value2"));
          const actualFormulas=wpsConnectorNormalizeValues(wpsConnectorMember(range,"Formula"));
          for(let ri=0;ri<b.formulas.length;ri++)for(let ci=0;ci<b.formulas[ri].length;ci++){
            const f=b.formulas[ri][ci];if(!f)continue;
            const actual=values[ri]?.[ci];
            if(actual===undefined||actual===null||actual===f||wpsConnectorEtNormalizeFormulaText(actualFormulas[ri]?.[ci])!==wpsConnectorEtNormalizeFormulaText(f))failures.push({sheetName:b.sheetName,address:b.address,rowOffset:ri,columnOffset:ci,error:"STALE_OR_UNAVAILABLE_FORMULA_RESULT"});
          }
        }
        return {ok:failures.length===0,checkedChunks:blocks.length,recalculated,failures:failures.slice(0,20),failureCount:failures.length};
      },
    });
  }
  if (handler) return handler(input);
  throw new Error(`Unsupported command: ${command.toolName}`);
}
async function wpsConnectorPollSession(sessionId, waitMs = 0) {
  const blocked = globalThis.wpsConnectorReceiptBlocks || (globalThis.wpsConnectorReceiptBlocks = Object.create(null));
  if (Object.keys(blocked).length) return { handled: false, waited: false, busy: true, blocked: true };
  const wait = Math.min(Math.max(Math.floor(Number(waitMs) || 0), 0), 25000);
  const query = wait > 0 ? `?waitMs=${wait}` : "";
  const startedAt = Date.now();
  wpsConnectorPollStats.nextRequests += 1;
  let json;
  try {
    json = await wpsConnectorRequest(
      `/api/sessions/${sessionId}/commands/next${query}`,
      wait > 0 ? { timeoutMs: wait + 5000 } : {},
    );
  } catch (error) {
    wpsConnectorPollStats.errors += 1;
    if (error?.code === "SESSION_NOT_FOUND") {
      return { handled: false, waited: false, busy: false };
    }
    throw error;
  }
  // Another session may have been blocked while this long poll was pending.
  // Do not execute the newly dispatched command in that case: the bridge must
  // handle its unknown outcome rather than permit another write locally.
  if (Object.keys(blocked).length) return { handled: false, waited: false, busy: true, blocked: true };
  if (!json?.command) {
    if (json?.busy === true) wpsConnectorPollStats.busyReturns += 1;
    else if (json?.waited === true) wpsConnectorPollStats.waitedReturns += 1;
    else wpsConnectorPollStats.immediateReturns += 1;
    return { handled: false, waited: json?.waited === true, busy: json?.busy === true };
  }
  const wakeLatencyMs = Date.now() - startedAt;
  wpsConnectorPollStats.wakeCount += 1;
  wpsConnectorPollStats.wakeLatencyMsSum += wakeLatencyMs;
  wpsConnectorPollStats.wakeLatencyMsMax = Math.max(wpsConnectorPollStats.wakeLatencyMsMax, wakeLatencyMs);
  const identity = { sessionId, executionId: json.command.executionId, documentKey: json.command.target?.documentKey || json.command.input?.__wpsConnectorTarget?.documentKey, toolName: json.command.toolName };
  let heartbeatBusy = false;
  let incrementalProgress = null, lastProgressSent = 0, progressSequence=0;
  const sendIncrementalProgress = (progress) => {
    const previous=incrementalProgress;progress={...progress,sequence:++progressSequence};incrementalProgress = progress;
    if (Date.now() - lastProgressSent < 500 && progress.phase === "writing" && progress.stage===previous?.stage) return;
    lastProgressSent = Date.now();
    void wpsConnectorRequest("/api/commands/" + json.command.commandId + "/heartbeat", { method: "POST", body: JSON.stringify({ ...identity, activeCommandId: json.command.commandId, progress }) }).catch(() => {});
  };
  if (json.command.input?.executionMode === "incremental") json.command.__incrementalProgressReporter = sendIncrementalProgress;
  const heartbeatTimer = setInterval(() => {
    if (heartbeatBusy || !identity.executionId) return;
    heartbeatBusy = true;
    void wpsConnectorRequest(`/api/commands/${json.command.commandId}/heartbeat`, { method: "POST", body: JSON.stringify({ ...identity, activeCommandId: json.command.commandId, ...(incrementalProgress ? { progress: incrementalProgress } : {}) }) })
      .catch(() => {}).finally(() => { heartbeatBusy = false; });
  }, 5000);
  let receipt;
  try {
    wpsConnectorActivateCommandTarget(json.command);
    const result = await wpsConnectorExecute(json.command);
    receipt = { ...identity, ok: true, result };
  } catch (error) {
    const details = wpsConnectorErrorDetails(error, json.command.toolName);
    details.details = { ...(details.details || {}), sessionId, toolName: json.command.toolName, requestedArgs: json.command.input || {}, hostMessage: details.details?.hostMessage || error?.message || String(error) };
    const redactor=globalThis.ConnectorIncremental?.redactImageDiagnostic;
    receipt = { ...identity, ok: false, error:typeof redactor==="function"?redactor(details,json.command.input):{code:details.code,phase:details.phase,message:"Native operation failed; diagnostic payload withheld."} };
  } finally {
    clearInterval(heartbeatTimer);
    delete json.command.__incrementalProgressReporter;
  }
  // Keep the exact receipt until acknowledged; never re-execute on transport failure.
  let receiptBody = JSON.stringify(receipt);
  // Read-only results may exceed the bridge's 8 MiB receipt limit. Return a
  // small explicit error instead of permanently blocking the command channel.
  // Never replace the receipt of any write or ambiguous operation.
  if (receipt.ok && receiptBody.length > 2796202 && /^(?:et\.(?:read_range|read_used_range|find_cells)|wpp\.(?:list_paragraphs|list_tables|read_table))$/.test(identity.toolName)) {
    let bytes = 0;
    for (const char of receiptBody) {
      const code = char.codePointAt(0);
      bytes += code <= 0x7f ? 1 : code <= 0x7ff ? 2 : code <= 0xffff ? 3 : 4;
      if (bytes > 8388608) break;
    }
    if (bytes > 8388608) receiptBody = JSON.stringify({ ...identity, ok: false, error: {
      code: "READ_RESULT_TOO_LARGE", message: "Read result exceeds the bridge limit; retry with smaller ranges, pages or fewer fields.", details: { maxBytes: 8388608 },
    } });
  }
  for (;;) {
    try {
      await wpsConnectorRequest(`/api/commands/${json.command.commandId}/result`, { method: "POST", body: receiptBody });
      break;
    } catch (error) {
      const status = Number(error?.httpStatus || 0);
      const code = String(error?.code || "");
      const permanent = /^(COMMAND_|RECEIPT_|UNAUTHORIZED|FORBIDDEN|INVALID_SESSION_TOKEN|SESSION_NOT_FOUND)/.test(code)
        || (status >= 400 && status < 500 && ![408, 425, 429].includes(status));
      if (permanent) {
        blocked[sessionId] = { commandId: json.command.commandId, receiptBody, code, httpStatus: status };
        console.error("[wps-connector] 回执被拒绝，会话已阻断，不再领取命令；请核实并对账。", { sessionId, commandId: json.command.commandId, code, httpStatus: status });
        return { handled: false, waited: false, busy: true, blocked: true };
      }
      await new Promise((resolve) => setTimeout(resolve, 2000));
    }
  }
  wpsConnectorPollStats.commandsHandled += 1;
  return { handled: true, waited: false, busy: false };
}
// 单会话循环：拿到命令就立刻再挂一次，直到这一轮没有命令为止。
async function wpsConnectorPollSessionLoop(sessionId, waitMs) {
  let handled = false;
  for (let guard = 0; guard < 50; guard += 1) {
    const outcome = await wpsConnectorPollSession(sessionId, waitMs);
    if (!outcome.handled) return { handled, waited: outcome.waited, busy: outcome.busy };
    handled = true;
    wpsConnectorWakeCommandPump(60000);
  }
  return { handled, waited: false, busy: false };
}
// options.background=true 时只负责"把空闲会话挂上长轮询"，立刻返回，
// 不等任何会话，避免一个会话的等待拖住其他会话（跨会话屏障）。
// 默认（面板/测试显式调用）仍然等待本轮发起的轮询完成，返回是否有命令被处理。
async function wpsConnectorPollOnce(options = {}) {
  if (wpsConnectorEnumerationFailed) return false;
  if (!wpsConnectorSessionId && wpsConnectorOpenSessionIds === null) await wpsConnectorRegister({ background: true });
  const host = wpsConnectorSessionInfo?.host || (wpsConnectorSessionId.match(/^wps-([^-]+)/)?.[1] || "") || wpsConnectorKnownHost;
  // ET can serve every workbook enumerated by this runtime, never every session
  // reported by the server (other processes and closed documents may be there).
  const sessionIds = host === "et" && wpsConnectorOpenSessionIds !== null
    ? wpsConnectorOpenSessionIds : (wpsConnectorSessionId ? [wpsConnectorSessionId] : []);
  const background = options?.background === true;
  const waitMs = background
    ? WPS_CONNECTOR_POLL_WAIT_MS
    : Math.max(0, Math.floor(Number(options?.waitMs) || 0));
  const started = [];
  for (const sessionId of [...new Set(sessionIds)]) {
    if (wpsConnectorPollInFlightSessions.has(sessionId)) {
      wpsConnectorPollStats.skippedInFlight += 1;
      continue;
    }
    wpsConnectorPollInFlightSessions.add(sessionId);
    const task = wpsConnectorPollSessionLoop(sessionId, waitMs)
      .then((outcome) => {
        // A successful long wait completed; don't leave Writer idle until the
        // next 15s timer. A busy/error reply still uses the existing backoff.
        if (background && wpsConnectorStarted && outcome.waited && !outcome.busy) {
          wpsConnectorSchedulePoll(WPS_CONNECTOR_POLL_WAKE_DELAY_MS, { explicit: true });
        }
        return outcome;
      })
      .finally(() => { wpsConnectorPollInFlightSessions.delete(sessionId); });
    started.push(background ? task.catch((error) => { console.error(error); return { handled: false }; }) : task);
  }
  if (background) return started.length > 0;
  const results = await Promise.all(started);
  return results.some((outcome) => outcome?.handled === true);
}
function wpsConnectorWakeCommandPump(durationMs = 6000) {
  wpsConnectorFastPollUntil = Math.max(wpsConnectorFastPollUntil, Date.now() + Math.max(1000, Number(durationMs) || 6000));
  if (wpsConnectorStarted) wpsConnectorSchedulePoll(WPS_CONNECTOR_POLL_WAKE_DELAY_MS, { explicit: true });
}
function wpsConnectorCurrentPollDelay() {
  const host = wpsConnectorSessionInfo?.host || (wpsConnectorSessionId.match(/^wps-([^-]+)/)?.[1] || "");
  if (host === "wpp") return Date.now() < wpsConnectorFastPollUntil ? WPS_CONNECTOR_WPP_ACTIVE_POLL_INTERVAL_MS : WPS_CONNECTOR_WPP_IDLE_POLL_INTERVAL_MS;
  return WPS_CONNECTOR_POLL_INTERVAL_MS;
}
function wpsConnectorSchedulePoll(delay, options = {}) {
  if (wpsConnectorPollTimer) clearTimeout(wpsConnectorPollTimer);
  const explicit = options?.explicit === true;
  const floor = explicit ? WPS_CONNECTOR_POLL_WAKE_DELAY_MS : WPS_CONNECTOR_POLL_MIN_INTERVAL_MS;
  const requested = Number(delay);
  const target = Number.isFinite(requested) && requested > 0 ? requested : wpsConnectorCurrentPollDelay();
  wpsConnectorPollTimer = setTimeout(async () => {
    if (wpsConnectorPollInFlight) return wpsConnectorSchedulePoll(wpsConnectorCurrentPollDelay());
    const startedAt = Date.now();
    wpsConnectorPollInFlight = true;
    try { await wpsConnectorPollOnce({ background: true }); } catch (error) { console.error(error); }
    finally {
      wpsConnectorPollInFlight = false;
      // 下一轮按当前间隔扣掉本轮耗时，避免"每轮白等一个完整间隔"。
      const known = wpsConnectorSessionInfo?.host === "et" ? wpsConnectorOpenSessionIds : (wpsConnectorSessionId ? [wpsConnectorSessionId] : []);
      const allWaiting = wpsConnectorStarted && known?.length && known.every(id => wpsConnectorPollInFlightSessions.has(id));
      const delay = allWaiting ? Math.max(3000, wpsConnectorCurrentPollDelay()) : wpsConnectorCurrentPollDelay();
      wpsConnectorSchedulePoll(Math.max(WPS_CONNECTOR_POLL_MIN_INTERVAL_MS, delay - (Date.now() - startedAt)));
    }
  }, Math.max(floor, target));
}
async function wpsConnectorHeartbeat() {
  if (wpsConnectorEnumerationFailed) return;
  const openSessionIds = Array.from(wpsConnectorOpenSessionIds || []);
  if (!openSessionIds.length) return;
  const activeSessionId = wpsConnectorSessionId || "";
  const currentHost = wpsConnectorSessionInfo?.host || (activeSessionId.match(/^wps-([^-]+)/)?.[1] || "");
  // Reconcile establishes the authoritative open-document set. Keep every open
  // background document alive too; command polling itself is not a heartbeat.
  // This transport-only fan-out avoids COM calls (especially important for Writer).
  const ackFreshMs = currentHost === "wpp" ? 12000 : 6000;
  const recentlyReconciled = id => wpsConnectorReconciledHeartbeatAt.has(id) && Date.now() - wpsConnectorReconciledHeartbeatAt.get(id) < ackFreshMs;
  const backgroundSessionIds = openSessionIds.filter((sessionId) => sessionId !== activeSessionId && !recentlyReconciled(sessionId));
  if (backgroundSessionIds.length) {
    const heartbeatBody = JSON.stringify({ commandProtocol: "execution-id-v1", clientVersion: WPS_CONNECTOR_CLIENT_VERSION, clientBuild: WPS_CONNECTOR_CLIENT_BUILD });
    const outcomes = await Promise.allSettled(backgroundSessionIds.map((sessionId) => wpsConnectorRequest(`/api/sessions/${sessionId}/heartbeat`, {
      method: "POST",
      body: heartbeatBody,
    })));
    for (const outcome of outcomes) {
      if (outcome.status === "rejected" && outcome.reason?.code !== "SESSION_NOT_FOUND") {
        throw outcome.reason;
      }
    }
  }
  if (!activeSessionId || !openSessionIds.includes(activeSessionId)) return;
  // Reconcile already observed the authoritative active identity and refreshed
  // the session. Commands still verify their target immediately before use.
  if (recentlyReconciled(activeSessionId) && wpsConnectorSessionInfo?.documentName && wpsConnectorSessionInfo?.documentKey
    && !(currentHost === "wpp" && /^wpp::[0-9a-f-]{20,}$/i.test(wpsConnectorSessionInfo.documentKey))) return;
  // WPS Writer typing is very sensitive to background Automation calls. Once the
  // Writer session is registered, keep heartbeat transport-only: do not re-read
  // document identity, selection, active context, or Tables unless the user clicks
  // an explicit command in the pane.
  if (currentHost === "wpp" && wpsConnectorSessionId) {
    if (!wpsConnectorSessionInfo?.documentName || !wpsConnectorSessionInfo?.documentKey || /^wpp::[0-9a-f-]{20,}$/i.test(wpsConnectorSessionInfo.documentKey)) {
      await wpsConnectorRegister({ background: true });
      return;
    }
    let json;
    try {
      json = await wpsConnectorRequest(`/api/sessions/${wpsConnectorSessionId}/heartbeat`, {
        method: "POST",
        body: JSON.stringify({ commandProtocol: "execution-id-v1", clientVersion: WPS_CONNECTOR_CLIENT_VERSION, clientBuild: WPS_CONNECTOR_CLIENT_BUILD }),
      });
    } catch (error) {
      if (error?.code === "SESSION_NOT_FOUND") {
        await wpsConnectorRegister({ background: true });
        return;
      }
      throw error;
    }
    wpsConnectorSessionInfo = {
      ...(window.wpsConnectorSessionInfo || wpsConnectorSessionInfo),
      host: json.session?.host || currentHost,
      documentName: json.session?.documentName || wpsConnectorSessionInfo?.documentName || "",
      documentKey: json.session?.documentKey || wpsConnectorSessionInfo?.documentKey || "",
      clientVersion: json.session?.clientVersion || WPS_CONNECTOR_CLIENT_VERSION,
      clientBuild: json.session?.clientBuild || WPS_CONNECTOR_CLIENT_BUILD,
    };
    if (typeof window !== "undefined") {
      window.wpsConnectorSessionInfo = wpsConnectorSessionInfo;
      window.dispatchEvent?.(new CustomEvent("wpsConnectorStateChanged"));
    }
    return;
  }
  if (currentHost === "et" && wpsConnectorSessionId && wpsConnectorSessionInfo?.documentKey && Date.now() - wpsConnectorLastIdentityRefreshAt < WPS_CONNECTOR_IDENTITY_REFRESH_INTERVAL_MS) {
    let json;
    try {
      json = await wpsConnectorRequest(`/api/sessions/${wpsConnectorSessionId}/heartbeat`, {
        method: "POST",
        body: JSON.stringify({ commandProtocol: "execution-id-v1", clientVersion: WPS_CONNECTOR_CLIENT_VERSION, clientBuild: WPS_CONNECTOR_CLIENT_BUILD }),
      });
    } catch (error) {
      if (error?.code === "SESSION_NOT_FOUND") {
        await wpsConnectorRegister({ background: true });
        return;
      }
      throw error;
    }
    wpsConnectorSessionInfo = {
      ...(window.wpsConnectorSessionInfo || wpsConnectorSessionInfo),
      host: json.session?.host || currentHost,
      documentName: json.session?.documentName || wpsConnectorSessionInfo?.documentName || "",
      documentKey: json.session?.documentKey || wpsConnectorSessionInfo?.documentKey || "",
      clientVersion: json.session?.clientVersion || WPS_CONNECTOR_CLIENT_VERSION,
      clientBuild: json.session?.clientBuild || WPS_CONNECTOR_CLIENT_BUILD,
    };
    if (typeof window !== "undefined") window.wpsConnectorSessionInfo = wpsConnectorSessionInfo;
    return;
  }
  const { host, documentIdentity, documentKey } = wpsConnectorScope();
  if (wpsConnectorSessionId !== `wps-${host}-${wpsConnectorHash(documentKey)}` || wpsConnectorCurrentDocumentKey !== documentKey) {
    await wpsConnectorRegister({ background: true });
    return;
  }
  let json;
  try {
    json = await wpsConnectorRequest(`/api/sessions/${wpsConnectorSessionId}/heartbeat`, {
      method: "POST",
      body: JSON.stringify({ documentIdentity, documentName: documentIdentity.name, documentKey, commandProtocol: "execution-id-v1", clientVersion: WPS_CONNECTOR_CLIENT_VERSION, clientBuild: WPS_CONNECTOR_CLIENT_BUILD }),
    });
  } catch (error) {
    if (error?.code === "SESSION_NOT_FOUND") {
      await wpsConnectorRegister({ background: true });
      return;
    }
    throw error;
  }
  wpsConnectorSessionInfo = {
    ...(window.wpsConnectorSessionInfo || wpsConnectorSessionInfo),
    host: json.session?.host || host,
    documentName: json.session?.documentName || documentIdentity.name,
    documentKey: json.session?.documentKey || documentKey,
    clientVersion: json.session?.clientVersion || WPS_CONNECTOR_CLIENT_VERSION,
    clientBuild: json.session?.clientBuild || WPS_CONNECTOR_CLIENT_BUILD,
  };
  if (typeof window !== "undefined") {
    window.wpsConnectorSessionInfo = wpsConnectorSessionInfo;
    window.dispatchEvent?.(new CustomEvent("wpsConnectorStateChanged"));
  }
}
function wpsConnectorCurrentHeartbeatDelay() {
  const host = wpsConnectorSessionInfo?.host || (wpsConnectorSessionId.match(/^wps-([^-]+)/)?.[1] || "");
  return host === "wpp" ? WPS_CONNECTOR_WPP_HEARTBEAT_INTERVAL_MS : WPS_CONNECTOR_HEARTBEAT_INTERVAL_MS;
}
function wpsConnectorCurrentReconcileDelay() {
  const host = wpsConnectorSessionInfo?.host || (wpsConnectorSessionId.match(/^wps-([^-]+)/)?.[1] || "");
  // 文字枚举 Documents 比表格枚举 Workbooks 重，间隔放长一点。
  return host === "wpp" ? WPS_CONNECTOR_WPP_RECONCILE_INTERVAL_MS : WPS_CONNECTOR_RECONCILE_INTERVAL_MS;
}
function wpsConnectorScheduleReconcile(delay) {
  if (wpsConnectorReconcileTimer) clearTimeout(wpsConnectorReconcileTimer);
  wpsConnectorReconcileTimer = setTimeout(async () => {
    if (wpsConnectorReconcileInFlight) return wpsConnectorScheduleReconcile(wpsConnectorCurrentReconcileDelay());
    wpsConnectorReconcileInFlight = true;
    try { await wpsConnectorReconcile(); } catch (error) { console.error(error); }
    finally {
      wpsConnectorReconcileInFlight = false;
      if (wpsConnectorStarted) wpsConnectorScheduleReconcile(wpsConnectorCurrentReconcileDelay());
    }
  }, Math.max(1000, Number(delay) || wpsConnectorCurrentReconcileDelay()));
}
function wpsConnectorScheduleHeartbeat(delay) {
  if (wpsConnectorHeartbeatTimer) clearTimeout(wpsConnectorHeartbeatTimer);
  wpsConnectorHeartbeatTimer = setTimeout(async () => {
    if (wpsConnectorHeartbeatInFlight) return wpsConnectorScheduleHeartbeat(wpsConnectorCurrentHeartbeatDelay());
    wpsConnectorHeartbeatInFlight = true;
    try { await wpsConnectorHeartbeat(); } catch (error) { console.error(error); }
    finally { wpsConnectorHeartbeatInFlight = false; wpsConnectorScheduleHeartbeat(wpsConnectorCurrentHeartbeatDelay()); }
  }, Math.max(1000, Number(delay) || wpsConnectorCurrentHeartbeatDelay()));
}
function wpsConnectorScheduleAutoStart() {
  if (wpsConnectorAutoStartScheduled || wpsConnectorStarted) return;
  wpsConnectorAutoStartScheduled = true;
  wpsConnectorAutoStartTimer = setTimeout(() => {
    wpsConnectorAutoStartTimer = null;
    wpsConnectorStart({ background: true }).catch(console.error);
  }, WPS_CONNECTOR_AUTOSTART_DELAY_MS);
}
async function wpsConnectorStart(options = {}) {
  if (wpsConnectorAutoStartTimer) clearTimeout(wpsConnectorAutoStartTimer);
  wpsConnectorAutoStartTimer = null;
  wpsConnectorAutoStartScheduled = false;
  if (wpsConnectorStarted) return;
  if (wpsConnectorStartPromise) return wpsConnectorStartPromise;
  wpsConnectorStartPromise = (async () => {
    await wpsConnectorRegister({ background: options.background !== false });
    // 注册完立刻报一次"开着哪些文档"，面板第一次刷新就能看到全部文件，
    // 不用等第一次心跳（文字的心跳间隔是 10 秒）。
    try { await wpsConnectorReconcile(); } catch (error) { console.error(error); }
    wpsConnectorStarted = true;
    wpsConnectorSchedulePoll(250);
    wpsConnectorScheduleHeartbeat(wpsConnectorCurrentHeartbeatDelay());
    wpsConnectorScheduleReconcile(wpsConnectorCurrentReconcileDelay());
  })();
  try {
    return await wpsConnectorStartPromise;
  } finally {
    wpsConnectorStartPromise = null;
  }
}
const wpsConnectorRuntimeGlobal = wpsConnectorGlobalObject();
wpsConnectorRuntimeGlobal.wpsConnectorStart = wpsConnectorStart;
wpsConnectorRuntimeGlobal.wpsConnectorOpenPane = wpsConnectorOpenPane;
wpsConnectorRuntimeGlobal.wpsConnectorWakeCommandPump = wpsConnectorWakeCommandPump;
wpsConnectorRuntimeGlobal.wpsConnectorPollOnce = wpsConnectorPollOnce;
wpsConnectorRuntimeGlobal.wpsConnectorPollStatsSnapshot = wpsConnectorPollStatsSnapshot;
wpsConnectorRuntimeGlobal.wpsConnectorEtFormulaDiagnosticsSnapshot = wpsConnectorEtFormulaDiagnosticsSnapshot;
wpsConnectorRuntimeGlobal.OnAction = OnAction;
wpsConnectorRuntimeGlobal.OnAddinLoad = OnAddinLoad;
wpsConnectorRuntimeGlobal.OnGetEnabled = OnGetEnabled;
wpsConnectorRuntimeGlobal.OnGetVisible = OnGetVisible;
wpsConnectorRuntimeGlobal.GetImage = GetImage;
wpsConnectorRuntimeGlobal.OnGetImage = GetImage;
// Keep aliases for WPS builds that normalize callback names differently.
wpsConnectorRuntimeGlobal.onAction = OnAction;
wpsConnectorRuntimeGlobal.onAddinLoad = OnAddinLoad;
if (typeof Application !== "undefined" || (typeof window !== "undefined" && window.Application)) wpsConnectorScheduleAutoStart();
