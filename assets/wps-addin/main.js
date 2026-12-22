// Only the registered local page may supply the bridge origin. Never trust
// storage or window overrides, and fail closed for file/remote pages.
function resolveWpsConnectorBridgeUrl() {
  const origin = String(location.origin || "");
  if (!/^https?:\/\/(?:localhost|127\.0\.0\.1|\[::1\])(?::\d+)?$/i.test(origin)) {
    throw new Error("WPS Connector requires a localhost page origin");
  }
  return origin;
}
const WPS_CONNECTOR_CLIENT_VERSION = "0.3.9";
const WPS_CONNECTOR_CLIENT_BUILD = "2026.12.18-dsh.5";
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
  const limit = Number.isFinite(requested) && requested > 0 ? requested : 0;
  if (!limit || shape.cellCount <= limit) return;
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
    : 0;
  if (!chunkRows || shape.rowCount <= chunkRows) return wpsConnectorNormalizeValues(wpsConnectorMember(range, "Value2"));
  const values = [];
  for (let rowStart = 0; rowStart < shape.rowCount; rowStart += chunkRows) {
    const rowEnd = Math.min(shape.rowCount - 1, rowStart + chunkRows - 1);
    const chunkAddress = wpsConnectorEtReadChunkAddress(shape, rowStart, rowEnd);
    const chunkRange = sheet.Range(chunkAddress);
    const chunk = wpsConnectorNormalizeValues(wpsConnectorMember(chunkRange, "Value2"));
    for (let index = 0; index <= rowEnd - rowStart; index += 1) {
      values.push(Array.isArray(chunk[index]) ? chunk[index].slice(0, shape.columnCount) : []);
    }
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
function wpsConnectorEtCellAt(range, row, column, worksheet = null) {
  const relativeRow = Math.max(1, Number(row) || 1);
  const relativeColumn = Math.max(1, Number(column) || 1);
  const startRow = Number(wpsConnectorMember(range, "Row")) || 1;
  const startColumn = Number(wpsConnectorMember(range, "Column")) || 1;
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
function wpsConnectorEtReadPropertyMatrix(range, shape, properties, options = {}, worksheet = null) {
  for (const property of properties) {
    let raw;
    try { raw = wpsConnectorEtMemberPath(range, property); } catch { raw = undefined; }
    const matrix = wpsConnectorEtTryMatrix(raw, shape);
    if (matrix) return matrix;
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
        if (value !== undefined && value !== null && value !== "") { matrix[row][column] = value; break; }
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
function wpsConnectorScope() {
  const app = wpsConnectorApp();
  const host = wpsConnectorDetectHost(app);
  const documentIdentity = wpsConnectorDocumentIdentity(app, host);
  // A host window alone is not a document. An unnamed real COM object has a
  // runtimeKey and remains eligible even if both Name and FullName are empty.
  const documentKey = documentIdentity.runtimeKey ? wpsConnectorDocumentKey(host, documentIdentity) : "";
  const sessionId = documentKey ? `wps-${host}-${wpsConnectorHash(documentKey)}` : "";
  const capabilities = host === "et" ? ["et.read_selection", "et.select_range", "et.inspect_sheet_overlays", "et.delete_sheet_overlays", "et.list_worksheets", "et.add_worksheet", "et.rename_worksheet", "et.delete_worksheet", "et.read_range", "et.read_used_range", "et.write_range", "et.format_range", "et.format_range_batch", "et.merge_cells", "et.unmerge_cells", "et.read_merged_cells", "et.read_format_sample", "et.verify_range", "et.clear_range", "et.insert_range", "et.delete_range", "et.find_cells", "et.write_blocks", "et.save_workbook", "et.create_chart", "et.insert_picture", "et.insert_shape"] : host === "wpp" ? ["wpp.read_selection", "wpp.read_document_identity", "wpp.read_document_text", "wpp.select_range", "wpp.select_paragraph", "wpp.select_current_paragraph", "wpp.get_selection_range", "wpp.list_paragraphs", "wpp.get_paragraph_range", "wpp.find_block", "wpp.find_text", "wpp.replace_text", "wpp.replace_text_batch", "wpp.replace_between_anchors", "wpp.replace_paragraph", "wpp.replace_current_paragraph", "wpp.replace_block", "wpp.insert_after_paragraph", "wpp.insert_before_paragraph", "wpp.insert_table_after_paragraph", "wpp.insert_table_before_paragraph", "wpp.read_format", "wpp.read_text_format", "wpp.apply_text_format", "wpp.read_paragraph_format", "wpp.apply_paragraph_format_by_indexes", "wpp.copy_paragraph_format", "wpp.copy_selected_paragraph_format_to_indexes", "wpp.compare_paragraph_format", "wpp.list_tables", "wpp.select_table", "wpp.replace_table_values", "wpp.ensure_table_sync_anchor", "wpp.resolve_table_sync_anchor", "wpp.read_table", "wpp.read_table_cell", "wpp.write_table_cell", "wpp.insert_table_rows", "wpp.delete_table_rows", "wpp.insert_table_columns", "wpp.delete_table_columns", "wpp.merge_table_cells", "wpp.format_table", "wpp.format_table_range", "wpp.format_table_rows", "wpp.format_table_columns", "wpp.read_table_format_sample", "wpp.read_table_format_range", "wpp.read_table_structure", "wpp.read_table_cell_styles", "wpp.read_table_format", "wpp.capture_table_format", "wpp.apply_table_format", "wpp.copy_table_style", "wpp.duplicate_table_appearance", "wpp.insert_table_with_layout", "wpp.reset_table_layout", "wpp.read_cell_format", "wpp.apply_cell_format", "wpp.read_row_heights", "wpp.set_row_heights", "wpp.read_column_widths", "wpp.set_column_widths", "wpp.read_merged_cells", "wpp.apply_merged_cells", "wpp.unmerge_table_cells", "wpp.insert_image", "wpp.read_images", "wpp.format_image", "wpp.delete_image", "wpp.add_comment", "wpp.add_comment_by_text", "wpp.add_comments_batch", "wpp.read_comments", "wpp.delete_comment", "wpp.set_track_changes", "wpp.read_revisions", "wpp.accept_revision", "wpp.reject_revision", "wpp.accept_all_revisions", "wpp.reject_all_revisions", "wpp.list_styles", "wpp.apply_style", "wpp.insert_page_break", "wpp.insert_paragraph_break", "wpp.delete_extra_blank_paragraphs", "wpp.save_document", "wpp.insert_text", "wpp.insert_news_article", "wpp.format_selection", "wpp.set_paragraph", "wpp.insert_table", "wps.open_pane"] : [];
  if (host === "et") capabilities.push("et.group_rows", "et.ungroup_rows", "et.read_row_outline");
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
  if (!Array.isArray(value) || !value.every((row) => Array.isArray(row))) {
    wpsConnectorFail("INVALID_ARGUMENT", String(field) + " must be a two-dimensional array.", { field, expected: "array[]", valueType: Array.isArray(value) ? "array" : typeof value });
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
  const { sheet, range, address } = wpsConnectorRange(input);
  try { if (typeof sheet.Activate === "function") sheet.Activate(); } catch {}
  try {
    if (typeof range.Select === "function") range.Select();
    else if (typeof wpsConnectorApp().Goto === "function") wpsConnectorApp().Goto(range);
    else wpsConnectorFail("HOST_UNSUPPORTED", "WPS Spreadsheet range Select API is not available.");
  } catch (error) {
    if (error?.code) throw error;
    wpsConnectorFail("ET_SELECT_RANGE_FAILED", "WPS Spreadsheet failed to select the requested range.", { hostMessage: error.message, sheetName: input.sheetName || "", address });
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
    items.push({ index: i, name: String(wpsConnectorMember(sheet, "Name") || ""), active: sheet === app.ActiveSheet });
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
function wpsConnectorEtRenameWorksheet(input = {}) {
  const sheet = wpsConnectorSheet({ sheetName: input.oldName });
  sheet.Name = input.newName;
  if (input.activate && typeof sheet.Activate === "function") sheet.Activate();
  return { host: "et", oldName: input.oldName, newName: input.newName, renamed: true };
}
function wpsConnectorEtDeleteWorksheet(input = {}) {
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
  wpsConnectorEtAssertReadLimit(shape, input);
  const values = await wpsConnectorEtReadValues(sheet, range, shape, input);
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
  try {
    const errorScan = wpsConnectorEtScanFormulaErrors(range, shape, sheet);
    if (errorScan.skipped) {
      result.formulaErrorScan = { skipped: true, reason: errorScan.reason, cellCount: errorScan.cellCount, limit: errorScan.limit };
    } else {
      result.formulaErrors = errorScan.errors;
      result.formulaErrorCount = errorScan.errors.length;
      result.formulaErrorScan = { skipped: false, cellCount: errorScan.cellCount, limit: errorScan.limit };
    }
  } catch (error) { result.formulaErrorWarning = error.message; }
  if (input.includeFormulas) {
    try { result.formulas = wpsConnectorMember(range, "Formula") || wpsConnectorMember(range, "FormulaLocal"); } catch (error) { result.formulaWarning = error.message; }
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
// 公式错误在 Value2 上表现为 null，只能逐格读宿主 Text 才能看见。
function wpsConnectorEtScanFormulaErrors(range, shape, worksheet = null, limit = WPS_CONNECTOR_ET_ERROR_SCAN_CELL_LIMIT) {
  const cellCount = shape.rowCount * shape.columnCount;
  if (cellCount > limit) {
    return { skipped: true, reason: `cell count ${cellCount} exceeds the ${limit} cell formula error scan limit`, cellCount, limit, errors: [] };
  }
  const startRow = Number(wpsConnectorMember(range, "Row")) || 1;
  const startColumn = Number(wpsConnectorMember(range, "Column")) || 1;
  const errors = [];
  for (let row = 1; row <= shape.rowCount; row += 1) {
    for (let column = 1; column <= shape.columnCount; column += 1) {
      const cell = wpsConnectorEtCellAt(range, row, column, worksheet);
      if (!cell) continue;
      const text = String(wpsConnectorSafeGet(cell, "Text") ?? "").trim();
      if (!text || !WPS_CONNECTOR_ET_ERROR_TOKENS.has(text.toUpperCase())) continue;
      const formula = String(wpsConnectorSafeGet(cell, "Formula") ?? wpsConnectorSafeGet(cell, "FormulaLocal") ?? "");
      errors.push({ address: wpsConnectorA1(startRow + row - 1, startColumn + column - 1), text, formula });
    }
  }
  return { skipped: false, reason: "", cellCount, limit, errors };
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
        const expectedFormula = derivedFormulas && Array.isArray(derivedFormulas[r]) ? derivedFormulas[r][c] : "";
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
        if (wpsConnectorEtNormalizeCompareValue(row[c]) !== wpsConnectorEtNormalizeCompareValue(actualValue)) {
          pushDiff(absoluteRow, absoluteColumn, "values", row[c], actualValue);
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
    truncated: diffs.length >= 20,
    sheetProtected: wpsConnectorEtSheetProtection(sheet),
  };
}
function wpsConnectorEtWriteFailure(prepared, verification, phase) {
  const sheetProtected = verification.sheetProtected === true;
  return {
    code: sheetProtected ? "SHEET_PROTECTED" : "WRITE_NOT_APPLIED",
    phase,
    message: sheetProtected
      ? "The worksheet is protected, so the host silently ignored the write; nothing was applied."
      : "The host reported success but the read-back does not match what was requested.",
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
    treatLeadingEqualsAsFormula: input.treatLeadingEqualsAsFormula !== false,
    skipOverwriteCheck: input.skipOverwriteCheck === true,
  };
  // 覆盖确认：目标区域已有内容时必须显式确认，否则这一块 0 写（语义对齐 Office 侧）。
  // write_blocks 在同一次同步调用里已经做过整批覆盖预检，跳过第二次重复扫描。
  if (!prepared.skipOverwriteCheck) wpsConnectorEtAssertOverwriteAllowed(prepared, input.overwriteConfirmed === true);
  return prepared;
}
function wpsConnectorEtApplyPreparedWrite(prepared) {
  const { sheet, range, address, requestedAddress, values, explicitFormulas, numberFormats, formulaRanges, treatLeadingEqualsAsFormula } = prepared;
  let formulasApplied = false;
  let numberFormatsApplied = false;
  if (values) range.Value2 = wpsConnectorNormalizeValues(values);
  const formulas = explicitFormulas || (treatLeadingEqualsAsFormula && values ? wpsConnectorLeadingEqualsToFormulas(values) : null);
  if (formulas) formulasApplied = wpsConnectorApplyFormulaMatrix(sheet, range, formulas);
  for (const item of formulaRanges) {
    if (wpsConnectorApplyFormulaMatrix(sheet, sheet.Range(item.address), item.formulas)) formulasApplied = true;
  }
  if (numberFormats) {
    // numberFormats 与写入区域同尺寸（上面已校验），不会再触发 WPS 的"同一格式铺满"或"丢行"。
    numberFormatsApplied = wpsConnectorSetMatrixProperty(range, "NumberFormatLocal", numberFormats);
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
  return {
    ...output,
    verified: true,
    verification: { status: "passed", ok: true, expectedCount: verification.expectedCount, checkedCount: verification.checkedCount, mismatchCount: 0, diffs: [], truncated: false },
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
function wpsConnectorEtFormatRange(input = {}) {
  const { sheet, range, address } = wpsConnectorRange(input);
  const applied = [];
  if (input.fontName) { range.Font.Name = input.fontName; applied.push("fontName"); }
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
  return { host: "et", sheetName: String(wpsConnectorCall(sheet.Name) || input.sheetName || ""), address, formatted: true, applied };
}
// et.format_range_batch 的扁平字段白名单：与 et.format_range 使用的字段一致。
const WPS_CONNECTOR_ET_FORMAT_FIELDS = ["fontName", "fontSize", "bold", "italic", "underline", "fontColor", "fillColor", "numberFormat", "horizontalAlignment", "verticalAlignment", "wrapText", "indentLevel", "leftIndent", "firstLineIndent", "rightIndent", "rowHeight", "columnWidth", "border", "borderColor", "autofit"];
const WPS_CONNECTOR_ET_FORMAT_ITEM_KEYS = ["sheetName", "address", "sessionId"];
// 批量格式：一次工具调用里连续格式化多个区域。整批先预检（字段 / 地址 / 工作表存在），
// 任一项预检失败则整批 0 应用；界面仍是一个 item 一个 item 应用（宿主只有单区域接口），
// 但只占用一次 tool 往返，避免调用方为标题 / 表头 / 数据区 / 列宽连发七八条 et.format_range。
function wpsConnectorEtFormatRangeBatch(input = {}) {
  const started = Date.now();
  const items = Array.isArray(input.items) ? input.items : [];
  if (!items.length) wpsConnectorFail("INVALID_ARGUMENT", "items 至少包含一个格式项。", { field: "items" });
  const preparedItems = [];
  const results = [];
  for (const [index, item] of items.entries()) {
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
      wpsConnectorSheet({ sheetName });
      preparedItems.push({ index, sheetName, address, format, result });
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
      const formatted = wpsConnectorEtFormatRange({ ...prepared.format, sheetName: prepared.sheetName, address: prepared.address });
      prepared.result.ok = true;
      prepared.result.applied = formatted.applied;
      if (!prepared.result.sheetName) prepared.result.sheetName = formatted.sheetName;
    } catch (error) {
      prepared.result.error = wpsConnectorErrorDetails(error, `item:${prepared.index}`);
    }
  }
  const okCount = results.filter((item) => item.ok).length;
  return { host: "et", itemCount: items.length, okCount, failedCount: items.length - okCount, results, timings: { totalMs: Date.now() - started } };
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
    const format = wpsConnectorPickFields(wpsConnectorReadFormats(range, false), fields);
    results.push({ address: safeAddress, format });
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
    const scan = wpsConnectorEtScanFormulaErrors(range, shape, sheet);
    formulaErrorScan = { skipped: scan.skipped, reason: scan.reason, cellCount: scan.cellCount, limit: scan.limit };
    if (!scan.skipped) {
      for (const item of scan.errors) {
        if (errors.some((existing) => existing.address === item.address)) continue;
        errors.push({ address: item.address, value: item.text, formula: item.formula });
      }
    }
  } catch (error) { formulaErrorScan = { skipped: true, reason: error.message }; }
  const checks = { formulaErrors: errors.length === 0 };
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
    ok: errors.length === 0 && valueDiffs.length === 0 && formulaDiffs.length === 0,
    checks,
    formulaErrorCount: errors.length,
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
  const values = wpsConnectorNormalizeValues(wpsConnectorMember(used, "Value2"));
  const shape = wpsConnectorRangeShape(used, values);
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
  if (input.verifyAfterBatch === true) return wpsConnectorEtWriteBlocksVerified(input);
  const blocks = Array.isArray(input.blocks) ? input.blocks : [];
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
    try {
      if (!block.address) wpsConnectorFail("INVALID_ADDRESS", "blocks[].address is required.", { field: "blocks[].address", index });
      if (block.values !== undefined || block.formulas || block.formulaRanges || block.numberFormats) {
        const prepared = wpsConnectorEtPrepareWrite({
          ...block,
          sessionId: input.sessionId,
          overwriteConfirmed: block.overwriteConfirmed === true || input.overwriteConfirmed === true,
          skipOverwriteCheck: true,
        });
        steps.push({ step: "write", ok: true, result: wpsConnectorEtApplyPreparedWrite(prepared) });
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
      }
      if (block.format) {
        steps.push({ step: "format", ok: true, result: wpsConnectorEtFormatRange({ ...block.format, sheetName: block.sheetName, address: block.address, sessionId: input.sessionId }) });
      }
      results.push({ index, address: block.address, ok: true, steps });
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
  return wpsConnectorEtStripSheetReferenceQuotes(String(value ?? "")).replace(/\s+/g, "").toLowerCase();
}
function wpsConnectorEtCompareValueMatrix(expected, actual, field, targetAddress) {
  const exp = wpsConnectorNormalizeValues(expected);
  const act = wpsConnectorNormalizeValues(actual);
  const diffs = [];
  for (let r = 0; r < exp.length && diffs.length < 20; r += 1) {
    const expRow = Array.isArray(exp[r]) ? exp[r] : [exp[r]];
    const actRow = Array.isArray(act[r]) ? act[r] : [act[r]];
    for (let c = 0; c < expRow.length && diffs.length < 20; c += 1) {
      if (wpsConnectorEtNormalizeCompareValue(expRow[c]) !== wpsConnectorEtNormalizeCompareValue(actRow[c])) {
        diffs.push({ address: targetAddress, field, row: r + 1, col: c + 1, expected: expRow[c], actual: actRow[c] ?? null });
      }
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
  const block = record.block;
  const sheet = record.preparedWrite?.sheet || wpsConnectorSheet({ sheetName: block.sheetName });
  const targetAddress = record.output?.address || block.address;
  const range = sheet.Range(targetAddress);
  let expectedCount = 0;
  let checkedCount = 0;
  if (block.values !== undefined) {
    expectedCount += 1;
    checkedCount += 1;
    diffs.push(...wpsConnectorEtCompareValueMatrix(block.values, wpsConnectorMember(range, "Value2"), "values", targetAddress));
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
  if (block.format) {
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
  return { expectedCount, checkedCount };
}
function wpsConnectorEtWriteBlocksVerified(input = {}) {
  const blocks = Array.isArray(input.blocks) ? input.blocks : [];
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
      if (record.hasWrite) record.preparedWrite = wpsConnectorEtPrepareWrite({ ...block, sessionId: input.sessionId, overwriteConfirmed: block.overwriteConfirmed === true || input.overwriteConfirmed === true });
      if (block.format) {
        wpsConnectorRange({ sheetName: block.sheetName, address: block.address });
        wpsConnectorAlignment(block.format.horizontalAlignment, "horizontalAlignment");
        wpsConnectorAlignment(block.format.verticalAlignment, "verticalAlignment");
        record.hasFormat = true;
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
        record.steps.push({ step: "format", ok: true, result: wpsConnectorEtFormatRange({ ...record.block.format, sheetName: record.block.sheetName, address: record.block.address, sessionId: input.sessionId }) });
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
  let expectedCount = 0;
  let checkedCount = 0;
  let verificationError = null;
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
    ? { status: "error", ok: false, expectedCount, checkedCount, mismatchCount: diffs.length, diffs: diffs.slice(0, 20), truncated: diffs.length > 20, error: verificationError }
    : {
        status: diffs.length === 0 ? "passed" : "mismatch",
        ok: diffs.length === 0,
        expectedCount,
        checkedCount,
        mismatchCount: diffs.length,
        diffs: diffs.slice(0, 20),
        truncated: diffs.length > 20,
      };
  const results = records.map((record) => {
    const output = { index: record.index, address: record.block.address || "", ok: record.ok, steps: record.steps || [] };
    if (record.skipped) output.skipped = true;
    if (record.error) output.error = record.error;
    return output;
  });
  timings.totalMs = Date.now() - started;
  return {
    host: "et", batchId, verifyAfterBatch: true, blockCount: blocks.length,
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
  for (let i = 0; i < model.normalizedToRaw.length; i += 1) if (model.normalizedToRaw[i] >= rawOffset) return i;
  return model.text.length;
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


function wpsConnectorWppRangeContext(range, cachedParagraphs = null) {
  const context = { paragraphIndex: null, isInsideTable: false, tableIndex: null, cellRow: null, cellColumn: null };
  try {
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
    const tables = wpsConnectorApp().ActiveDocument?.Tables;
    const tableCount = Number(wpsConnectorSafeGet(tables, "Count") || 0);
    const start = Number(wpsConnectorSafeGet(range, "Start"));
    for (let i = 1; i <= tableCount; i += 1) {
      const tr = tables.Item(i).Range;
      const ts = Number(wpsConnectorSafeGet(tr, "Start"));
      const te = Number(wpsConnectorSafeGet(tr, "End"));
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
  const context = options ? wpsConnectorWppRangeContext(range, options.bounds()) : null;
  const details = wpsConnectorWppRangeDetails(range, options ? { model: options.model(), context } : {});
  const text = details.text.replace(new RegExp("\\n+$", "g"), "");
  return { index: paragraphIndex, paragraphIndex, paragraphCount, text, preview: text.slice(0, 240), range: details, styleName: wpsConnectorWppRangeStyleName(range), formatSummary: wpsConnectorWppParagraphFormatSummary(range), ...(context || wpsConnectorWppRangeContext(range)) };
}
function wpsConnectorWppParagraphLightItem(index, options = {}) {
  const { paragraphIndex, paragraphCount, range } = wpsConnectorWppParagraphRange(index);
  const fields = Array.isArray(options.fields) && options.fields.length ? options.fields : null;
  const want = (name, fallback) => !fields || fields.includes(name) ? true : Boolean(fallback);
  const wantTexture = want("text", want("preview", want("range", options.needRange)));
  const rawText = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(range?.Text));
  const text = rawText.replace(new RegExp("\\n+$", "g"), "");
  const wantStyle = !fields || fields.includes("style") || fields.includes("styleName");
  const wantRange = !fields || fields.includes("range") || options.needRange === true;
  const wantPreview = !fields || fields.includes("preview");
  let rangeValue = null;
  if (wantRange || wantTexture) {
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
  let cachedBounds = null;
  const fullOptions = {
    paragraphs, count,
    model: () => cachedModel || (cachedModel = wpsConnectorWppTextModel()),
    bounds: () => {
      if (cachedBounds) return cachedBounds;
      cachedBounds = Array.from({ length: count }, (_, n) => {
        try {
          const range = paragraphs.Item(n + 1).Range;
          return { start: Number(wpsConnectorSafeGet(range, "Start")), end: Number(wpsConnectorSafeGet(range, "End")) };
        } catch { return null; }
      });
      return cachedBounds;
    },
  };
  let lastIndex = startIndex - 1;
  let stoppedByTimeout = false;
  for (let i = startIndex; i <= count && i <= endIndex && items.length < maxCount; i += 1) {
    if (Date.now() - started > maxMs) { stoppedByTimeout = true; break; }
    let full = null;
    try {
      if (fastPartTexts) {
        const fastText = fastPartTexts[i - 1].replace(new RegExp("\\n+$", "g"), "");
        full = { index: i, paragraphIndex: i, paragraphCount: count, text: fastText, preview: fastText.slice(0, 240), range: null, styleName: "", indexSource: "content-text-split" };
      } else {
        full = lightweight ? wpsConnectorWppParagraphLightItem(i, { fields, needRange: fieldsNeedRange }) : wpsConnectorWppParagraphItem(i, fullOptions);
      }
    }
    catch (error) { full = { index: i, paragraphIndex: i, paragraphCount: count, text: "", preview: "", range: null, styleName: "", error: { message: error.message || String(error) } }; }
    lastIndex = i;
    if (rangeMode === "text") {
      if (!full.range) continue;
      const rangeEnd = full.range.normalizedEnd ?? full.range.nativeEnd;
      const rangeStart = full.range.normalizedStart ?? full.range.nativeStart;
      if (start !== null && rangeEnd < start) continue;
      if (end !== null && rangeStart > end) continue;
    }
    const item = { index: full.index, paragraphIndex: full.paragraphIndex, paragraphCount: full.paragraphCount, text: full.text, preview: full.preview, range: full.range, styleName: full.styleName, isInsideTable: full.isInsideTable, tableIndex: full.tableIndex, cellRow: full.cellRow, cellColumn: full.cellColumn, indexSource: full.indexSource || "native" };
    if (includeFormatSummary && !lightweight) item.formatSummary = full.formatSummary;
    if (fields) {
      const light = {};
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
  return { host: "wpp", paragraphCount: count, count: items.length, startIndex, endIndex, maxCount, maxMs, elapsedMs: Date.now() - started, nextStartIndex, truncated: nextStartIndex !== null, stoppedByTimeout, lightweight, fastPath: Boolean(fastPartTexts), ...(fastPathReason ? { fastPathReason, fallbackReason: fastPathReason } : {}), ...(fastPathProof ? { fastPathProof } : {}), paragraphs: items };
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

function wpsConnectorWppReplaceTextBatch(input = {}) {
  const started = Date.now();
  const items = Array.isArray(input.items) ? input.items : [];
  if (!items.length) wpsConnectorFail("INVALID_ARGUMENT", "items is required and must contain at least one replacement.", { field: "items" });
  // Revision gate runs before any search or write. TrackRevisions is never toggled:
  // if the final visible text cannot be read back, the batch is refused outright.
  const revisionGate = wpsConnectorWppRequireVerifiableRevisionMode(input);
  const readModel = revisionGate.readModel;
  const modelBefore = readModel();
  const contentStart = Number(wpsConnectorSafeGet(modelBefore.content, "Start") || 0);
  const planned = [];
  const itemMeta = [];
  // Preflight: resolve every target before the first write. Any failure means zero writes.
  for (let itemIndex = 0; itemIndex < items.length; itemIndex += 1) {
    const item = items[itemIndex] || {};
    const findText = String(item.findText || "");
    if (!findText) wpsConnectorFail("INVALID_ARGUMENT", "items[].findText is required.", { field: "items[].findText", itemIndex });
    const replaceText = String(item.replaceText ?? "");
    const found = wpsConnectorWppTextTargets({ ...item, query: findText, maxResults: item.maxResults || 1000 });
    if (found.truncated) {
      wpsConnectorFail("TARGET_SEARCH_INCOMPLETE", "Target search hit maxResults, so completeness cannot be proven; nothing was written.", { itemIndex, opId: item.opId, findText, maxResults: item.maxResults || 1000, count: found.count });
    }
    const targets = found.targets;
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
      const normalizedStart = wpsConnectorWppNormalizeRangeText(wpsConnectorCall(modelBefore.document.Range(contentStart, nativeStart).Text)).length;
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
  let verification = null;
  if (input.verifyAfterBatch !== false) {
    if (applied.length || planned.length) {
      verification = wpsConnectorWppVerifyReplacements({
        beforeText: modelBefore.text,
        applied,
        itemMeta,
        readModel,
        plannedCount: planned.length,
      });
    }
  }
  const revisionStateAfter = wpsConnectorWppRevisionState();
  const appliedItemCount = itemResults.filter((result) => result.replacedCount > 0).length;
  const interrupted = Boolean(writeError) || stopped.length > 0;
  return {
    host: "wpp", batchId: `wpp-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`,
    status: writeError ? "write_aborted" : stopped.length ? "stopped_before_write" : verification?.ok === false ? "verification_failed" : "completed",
    verifyAfterBatch: input.verifyAfterBatch !== false,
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
  const values = [];
  for (let r = 1; r <= rowCount; r += 1) {
    const row = [];
    for (let c = 1; c <= columnCount; c += 1) row.push(wpsConnectorWppTableCellText(table, r, c));
    values.push(row);
  }
  return { host: "wpp", tableIndex, tableCount: count, rowCount, columnCount, values };
}

function wpsConnectorWppListTables(input = {}) {
  const app = wpsConnectorApp();
  const tables = app.ActiveDocument?.Tables;
  if (!tables) wpsConnectorFail("HOST_UNSUPPORTED", "WPS Writer tables collection is not available.");
  const count = Number(wpsConnectorMember(tables, "Count") || 0);
  const maxTables = Math.min(count, input.maxTables === undefined ? count : wpsConnectorInteger(input.maxTables, "maxTables", 1));
  const includeValues = input.includeValues !== false;
  const maxRows = input.maxRows === undefined ? 500 : wpsConnectorInteger(input.maxRows, "maxRows", 1);
  const maxColumns = input.maxColumns === undefined ? 200 : wpsConnectorInteger(input.maxColumns, "maxColumns", 1);
  const items = [];
  for (let oneBased = 1; oneBased <= maxTables; oneBased += 1) {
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
  return { host: "wpp", count, tableCount: count, tables: items, truncated: maxTables < count };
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
  if (input.includeMergedCells !== false) out.mergedCells = wpsConnectorWppReadMergedCells({ tableIndex }).mergedCells;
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

function wpsConnectorWppInsertText(input) {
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
async function wpsConnectorExecute(command) {
  if (command.toolName === "et.read_selection") return wpsConnectorEtSelection(command.input || {});
  if (command.toolName === "et.select_range") return wpsConnectorEtSelectRange(command.input || {});
  if (command.toolName === "et.inspect_sheet_overlays") return wpsConnectorEtSheetOverlays(command.input || {});
  if (command.toolName === "et.delete_sheet_overlays") return wpsConnectorEtDeleteSheetOverlays(command.input || {});
  if (command.toolName === "et.list_worksheets") return wpsConnectorEtListWorksheets(command.input || {});
  if (command.toolName === "et.add_worksheet") return wpsConnectorEtAddWorksheet(command.input || {});
  if (command.toolName === "et.rename_worksheet") return wpsConnectorEtRenameWorksheet(command.input || {});
  if (command.toolName === "et.delete_worksheet") return wpsConnectorEtDeleteWorksheet(command.input || {});
  if (command.toolName === "et.read_range") return wpsConnectorEtReadRange(command.input || {});
  if (command.toolName === "et.read_used_range") return wpsConnectorEtReadUsedRange(command.input || {});
  if (command.toolName === "et.write_range") return wpsConnectorEtWriteRange(command.input || {});
  if (command.toolName === "et.format_range") return wpsConnectorEtFormatRange(command.input || {});
  if (command.toolName === "et.format_range_batch") return wpsConnectorEtFormatRangeBatch(command.input || {});
  if (command.toolName === "et.merge_cells") return wpsConnectorEtMergeCells(command.input || {});
  if (command.toolName === "et.unmerge_cells") return wpsConnectorEtUnmergeCells(command.input || {});
  if (command.toolName === "et.read_merged_cells") return wpsConnectorEtReadMergedCells(command.input || {});
  if (command.toolName === "et.clear_range") return wpsConnectorEtClearRange(command.input || {});
  if (command.toolName === "et.insert_range") return wpsConnectorEtInsertRange(command.input || {});
  if (command.toolName === "et.delete_range") return wpsConnectorEtDeleteRange(command.input || {});
  if (command.toolName === "et.group_rows") return wpsConnectorEtApplyRowOutline(command.input || {}, "group");
  if (command.toolName === "et.ungroup_rows") return wpsConnectorEtApplyRowOutline(command.input || {}, "ungroup");
  if (command.toolName === "et.read_row_outline") return wpsConnectorEtReadRowOutline(command.input || {});
  if (command.toolName === "et.find_cells") return wpsConnectorEtFindCells(command.input || {});
  if (command.toolName === "et.read_format_sample") return wpsConnectorEtReadFormatSample(command.input || {});
  if (command.toolName === "et.verify_range") return wpsConnectorEtVerifyRange(command.input || {});
  if (command.toolName === "et.write_blocks") return wpsConnectorEtWriteBlocks(command.input || {});
  if (command.toolName === "et.save_workbook") return wpsConnectorEtSaveWorkbook(command.input || {});
  if (command.toolName === "et.create_chart") return wpsConnectorEtCreateChart(command.input || {});
  if (command.toolName === "et.insert_picture") return wpsConnectorEtInsertPicture(command.input || {});
  if (command.toolName === "et.insert_shape") return wpsConnectorEtInsertShape(command.input || {});
  if (command.toolName === "wpp.read_selection") return wpsConnectorWppSelection(command.input || {});
  if (command.toolName === "wpp.read_document_identity") return wpsConnectorWppDocumentIdentity(command.input || {});
  if (command.toolName === "wpp.read_document_text") return wpsConnectorWppReadDocumentText(command.input || {});
  if (command.toolName === "wpp.select_range") return wpsConnectorWppSelectRange(command.input || {});
  if (command.toolName === "wpp.select_paragraph") return wpsConnectorWppSelectParagraph(command.input || {});
  if (command.toolName === "wpp.select_current_paragraph") return wpsConnectorWppSelectCurrentParagraph(command.input || {});
  if (command.toolName === "wpp.get_selection_range") return wpsConnectorWppGetSelectionRange(command.input || {});
  if (command.toolName === "wpp.list_paragraphs") return wpsConnectorWppListParagraphs(command.input || {});
  if (command.toolName === "wpp.get_paragraph_range") return wpsConnectorWppGetParagraphRange(command.input || {});
  if (command.toolName === "wpp.find_block") return wpsConnectorWppFindBlock(command.input || {});
  if (command.toolName === "wpp.find_text") return wpsConnectorWppFindText(command.input || {});
  if (command.toolName === "wpp.replace_text") return wpsConnectorWppReplaceText(command.input || {});
  if (command.toolName === "wpp.replace_text_batch") return wpsConnectorWppReplaceTextBatch(command.input || {});
  if (command.toolName === "wpp.replace_between_anchors") return wpsConnectorWppReplaceBetweenAnchors(command.input || {});
  if (command.toolName === "wpp.replace_paragraph") return wpsConnectorWppReplaceParagraph(command.input || {});
  if (command.toolName === "wpp.replace_current_paragraph") return wpsConnectorWppReplaceCurrentParagraph(command.input || {});
  if (command.toolName === "wpp.replace_block") return wpsConnectorWppReplaceBlock(command.input || {});
  if (command.toolName === "wpp.insert_after_paragraph") return wpsConnectorWppInsertTextAtParagraph(command.input || {}, "after");
  if (command.toolName === "wpp.insert_before_paragraph") return wpsConnectorWppInsertTextAtParagraph(command.input || {}, "before");
  if (command.toolName === "wpp.insert_table_after_paragraph") return wpsConnectorWppInsertTableAtParagraph(command.input || {}, "after");
  if (command.toolName === "wpp.insert_table_before_paragraph") return wpsConnectorWppInsertTableAtParagraph(command.input || {}, "before");
  if (command.toolName === "wpp.read_format") return wpsConnectorWppReadFormat(command.input || {});
  if (command.toolName === "wpp.read_text_format") return wpsConnectorWppReadTextFormat(command.input || {});
  if (command.toolName === "wpp.apply_text_format") return wpsConnectorWppApplyTextFormat(command.input || {});
  if (command.toolName === "wpp.read_paragraph_format") return wpsConnectorWppReadParagraphFormat(command.input || {});
  if (command.toolName === "wpp.apply_paragraph_format_by_indexes") return wpsConnectorWppApplyParagraphFormatByIndexes(command.input || {});
  if (command.toolName === "wpp.copy_paragraph_format") return wpsConnectorWppCopyParagraphFormat(command.input || {});
  if (command.toolName === "wpp.copy_selected_paragraph_format_to_indexes") return wpsConnectorWppCopySelectedParagraphFormatToIndexes(command.input || {});
  if (command.toolName === "wpp.compare_paragraph_format") return wpsConnectorWppCompareParagraphFormat(command.input || {});
  if (command.toolName === "wpp.list_tables") return wpsConnectorWppListTables(command.input || {});
  if (command.toolName === "wpp.select_table") return wpsConnectorWppSelectTable(command.input || {});
  if (command.toolName === "wpp.replace_table_values") return wpsConnectorWppReplaceTableValues(command.input || {});
  if (command.toolName === "wpp.ensure_table_sync_anchor") return wpsConnectorWppEnsureTableSyncAnchor(command.input || {});
  if (command.toolName === "wpp.resolve_table_sync_anchor") return wpsConnectorWppResolveTableSyncAnchor(command.input || {});
  if (command.toolName === "wpp.read_table") return wpsConnectorWppReadTable(command.input || {});
  if (command.toolName === "wpp.read_table_cell") return wpsConnectorWppReadTableCell(command.input || {});
  if (command.toolName === "wpp.write_table_cell") return wpsConnectorWppWriteTableCell(command.input || {});
  if (command.toolName === "wpp.insert_table_rows") return wpsConnectorWppInsertTableRows(command.input || {});
  if (command.toolName === "wpp.delete_table_rows") return wpsConnectorWppDeleteTableRows(command.input || {});
  if (command.toolName === "wpp.insert_table_columns") return wpsConnectorWppInsertTableColumns(command.input || {});
  if (command.toolName === "wpp.delete_table_columns") return wpsConnectorWppDeleteTableColumns(command.input || {});
  if (command.toolName === "wpp.merge_table_cells") return wpsConnectorWppMergeTableCells(command.input || {});
  if (command.toolName === "wpp.format_table") return wpsConnectorWppFormatTable(command.input || {});
  if (command.toolName === "wpp.format_table_range") return wpsConnectorWppFormatTableRange(command.input || {});
  if (command.toolName === "wpp.format_table_rows") return wpsConnectorWppFormatTableRows(command.input || {});
  if (command.toolName === "wpp.format_table_columns") return wpsConnectorWppFormatTableColumns(command.input || {});
  if (command.toolName === "wpp.read_table_format_sample") return wpsConnectorWppReadTableFormatSample(command.input || {});
  if (command.toolName === "wpp.read_table_format_range") return wpsConnectorWppReadTableFormatRange(command.input || {});
  if (command.toolName === "wpp.read_table_structure") return wpsConnectorWppReadTableStructure(command.input || {});
  if (command.toolName === "wpp.read_table_cell_styles") return wpsConnectorWppReadTableCellStyles(command.input || {});
  if (command.toolName === "wpp.read_table_format") return wpsConnectorWppReadTableFormat(command.input || {});
  if (command.toolName === "wpp.capture_table_format") return wpsConnectorWppCaptureTableFormat(command.input || {});
  if (command.toolName === "wpp.apply_table_format") return wpsConnectorWppApplyTableFormat(command.input || {});
  if (command.toolName === "wpp.copy_table_style") return wpsConnectorWppCopyTableStyle(command.input || {});
  if (command.toolName === "wpp.duplicate_table_appearance") return wpsConnectorWppDuplicateTableAppearance(command.input || {});
  if (command.toolName === "wpp.insert_table_with_layout") return wpsConnectorWppInsertTableWithLayout(command.input || {});
  if (command.toolName === "wpp.reset_table_layout") return wpsConnectorWppResetTableLayout(command.input || {});
  if (command.toolName === "wpp.read_cell_format") return wpsConnectorWppReadCellFormat(command.input || {});
  if (command.toolName === "wpp.apply_cell_format") return wpsConnectorWppApplyCellFormat(command.input || {});
  if (command.toolName === "wpp.read_row_heights") return wpsConnectorWppReadRowHeights(command.input || {});
  if (command.toolName === "wpp.set_row_heights") return wpsConnectorWppSetRowHeights(command.input || {});
  if (command.toolName === "wpp.read_column_widths") return wpsConnectorWppReadColumnWidths(command.input || {});
  if (command.toolName === "wpp.set_column_widths") return wpsConnectorWppSetColumnWidths(command.input || {});
  if (command.toolName === "wpp.read_merged_cells") return wpsConnectorWppReadMergedCells(command.input || {});
  if (command.toolName === "wpp.apply_merged_cells") return wpsConnectorWppApplyMergedCells(command.input || {});
  if (command.toolName === "wpp.unmerge_table_cells") return wpsConnectorWppUnmergeTableCells(command.input || {});
  if (command.toolName === "wpp.insert_image") return wpsConnectorWppInsertImage(command.input || {});
  if (command.toolName === "wpp.read_images") return wpsConnectorWppReadImages(command.input || {});
  if (command.toolName === "wpp.format_image") return wpsConnectorWppFormatImage(command.input || {});
  if (command.toolName === "wpp.delete_image") return wpsConnectorWppDeleteImage(command.input || {});
  if (command.toolName === "wpp.add_comment") return wpsConnectorWppAddComment(command.input || {});
  if (command.toolName === "wpp.add_comment_by_text") return wpsConnectorWppAddCommentByText(command.input || {});
  if (command.toolName === "wpp.add_comments_batch") return wpsConnectorWppAddCommentsBatch(command.input || {});
  if (command.toolName === "wpp.read_comments") return wpsConnectorWppReadComments(command.input || {});
  if (command.toolName === "wpp.delete_comment") return wpsConnectorWppDeleteComment(command.input || {});
  if (command.toolName === "wpp.set_track_changes") return wpsConnectorWppSetTrackChanges(command.input || {});
  if (command.toolName === "wpp.read_revisions") return wpsConnectorWppReadRevisions(command.input || {});
  if (command.toolName === "wpp.accept_revision") return wpsConnectorWppAcceptRevision(command.input || {});
  if (command.toolName === "wpp.reject_revision") return wpsConnectorWppRejectRevision(command.input || {});
  if (command.toolName === "wpp.accept_all_revisions") return wpsConnectorWppAcceptAllRevisions(command.input || {});
  if (command.toolName === "wpp.reject_all_revisions") return wpsConnectorWppRejectAllRevisions(command.input || {});
  if (command.toolName === "wpp.list_styles") return wpsConnectorWppListStyles(command.input || {});
  if (command.toolName === "wpp.apply_style") return wpsConnectorWppApplyStyle(command.input || {});
  if (command.toolName === "wpp.insert_page_break") return wpsConnectorWppInsertPageBreak(command.input || {});
  if (command.toolName === "wpp.insert_paragraph_break") return wpsConnectorWppInsertParagraphBreak(command.input || {});
  if (command.toolName === "wpp.delete_extra_blank_paragraphs") return wpsConnectorWppDeleteExtraBlankParagraphs(command.input || {});
  if (command.toolName === "wpp.save_document") return wpsConnectorWppSaveDocument(command.input || {});
  if (command.toolName === "wpp.insert_text") return wpsConnectorWppInsertText(command.input || {});
  if (command.toolName === "wpp.insert_news_article") return wpsConnectorWppInsertNewsArticle(command.input || {});
  if (command.toolName === "wpp.format_selection") return wpsConnectorWppFormatSelection(command.input || {});
  if (command.toolName === "wpp.set_paragraph") return wpsConnectorWppSetParagraph(command.input || {});
  if (command.toolName === "wpp.insert_table") return wpsConnectorWppInsertTable(command.input || {});
  if (command.toolName === "wps.open_pane") return wpsConnectorOpenPane(command.input || {});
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
  const heartbeatTimer = setInterval(() => {
    if (heartbeatBusy || !identity.executionId) return;
    heartbeatBusy = true;
    void wpsConnectorRequest(`/api/commands/${json.command.commandId}/heartbeat`, { method: "POST", body: JSON.stringify({ ...identity, activeCommandId: json.command.commandId }) })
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
    receipt = { ...identity, ok: false, error: details };
  } finally {
    clearInterval(heartbeatTimer);
  }
  // Keep the exact receipt until acknowledged; never re-execute on transport failure.
  const receiptBody = JSON.stringify(receipt);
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
      wpsConnectorSchedulePoll(Math.max(WPS_CONNECTOR_POLL_MIN_INTERVAL_MS, wpsConnectorCurrentPollDelay() - (Date.now() - startedAt)));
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
  for (const sessionId of openSessionIds) {
    if (sessionId === activeSessionId) continue;
    try {
      await wpsConnectorRequest(`/api/sessions/${sessionId}/heartbeat`, {
        method: "POST",
        body: JSON.stringify({ commandProtocol: "execution-id-v1", clientVersion: WPS_CONNECTOR_CLIENT_VERSION, clientBuild: WPS_CONNECTOR_CLIENT_BUILD }),
      });
    } catch (error) {
      if (error?.code !== "SESSION_NOT_FOUND") throw error;
      // A later successful reconcile will re-register currently open documents.
    }
  }
  if (!activeSessionId || !openSessionIds.includes(activeSessionId)) return;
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
