// Connector Suite DSH —— Office 侧加载项脚本（极简版）。
//
// 这个面板只做一件事：把当前打开的 Office 文档注册成一个会话，交给 DSH 对话去读写。
// 绑定、授权、表格同步、表格格式、Agent 对话全部由 DSH 侧发起，这里不再提供任何入口，
// 也不保存任何连接配置——接口地址固定取当前页面 origin。
const OFFICE_CONNECTOR_CLIENT_VERSION = "0.1.0";
const OFFICE_CONNECTOR_CLIENT_BUILD = "20261222-merge-cells.1";

// 面板上只有四个展示节点和一个刷新按钮。
const statusNode = document.getElementById("status");
const hostNode = document.getElementById("host");
const documentNode = document.getElementById("document");
const sessionNode = document.getElementById("session");
const refreshButton = document.getElementById("refresh");

let commandLoopStarted = false;


const ADDON_FALLBACK_ORIGIN = "https://localhost:40261";

// 面板不做任何连接配置：接口地址就是加载项页面自己的来源，不读本地存储、不读全局变量。
function resolveAddonBaseUrl() {
  // file:// 之类的环境里 location.origin 是字符串 "null"，拿不到可用地址，只能退回兜底值。
  const origin = String(location.origin || "");
  const usable = /^https?:\/\//.test(origin) ? origin : ADDON_FALLBACK_ORIGIN;
  return usable.replace(/\/$/, "");
}

const bridgeUrl = resolveAddonBaseUrl();

// 会话号不再从 localStorage 取：Excel 与 Word 的任务窗格同源，共用一个键会互相顶掉。
// 注册时按「宿主 + 文档键」算出来，同一个文档永远得到同一个会话号。
let sessionId = "";

let token = localStorage.getItem("officeConnectorSessionToken") || "";

let host = "";



const excelDataValidationCache = new Map();

const wordTableOoxmlResults = new WeakMap();
localStorage.removeItem("officeConnectorHideAfterRegister");

function wordTableShape(table) {
  const rowCount = Number(table?.rowCount || 0) || (Array.isArray(table?.preview) ? table.preview.length : 0);
  const columnCount = Number(table?.columnCount || 0) || Math.max(0, ...(table?.preview || []).map((row) => (Array.isArray(row) ? row.length : 0)));
  return { rowCount, columnCount };
}

function timeout(ms) {
  return new Promise((_, reject) => {
    setTimeout(() => reject(new Error(`timed out after ${ms}ms`)), ms);
  });
}

async function hideTaskpane(reason) {
  if (!Office.addin?.hide) {
    log("hide unavailable", { reason });
    return false;
  }
  log("hide requested", { reason });
  await Promise.race([Office.addin.hide(), timeout(2500)]);
  log("hide completed", { reason });
  return true;
}

async function executeOfficeCommand(command) {
  if (command.toolName === "office.hide_taskpane") {
    try {
      return { hidden: await hideTaskpane("tool command") };
    } catch (error) {
      return { hidden: false, error: error.message };
    }
  }
  return null;
}

// 插件版后台对 /api/* 强制校验访问标识（handshake 换 token）。
// 握手本身不带 token，其余请求都要带；拿到过就复用，401 时重握一次再重试。

let handshakePromise = null;

async function handshake() {
  if (handshakePromise) return handshakePromise;
  handshakePromise = (async () => {
    try {
      const res = await fetch(`${bridgeUrl}/api/handshake`, { headers: { "content-type": "application/json" } });
      const json = await res.json();
      if (json && json.token) {
        token = String(json.token);
        localStorage.setItem("officeConnectorSessionToken", token);
      }
      return token;
    } catch {
      return token;
    } finally {
      handshakePromise = null;
    }
  })();
  return handshakePromise;
}

async function request(path, options = {}) {
  const send = async (bearer) => {
    const headers = { "content-type": "application/json", ...(options.headers || {}) };
    if (bearer) headers.authorization = `Bearer ${bearer}`;
    return fetch(`${bridgeUrl}${path}`, { ...options, headers });
  };
  if (!token && !path.startsWith("/api/handshake")) await handshake();
  let res = await send(token);
  // 插件重启会换 token，旧 token 立刻失效。重握一次再试，避免整个注册链路卡死。
  if (res.status === 401 && !path.startsWith("/api/handshake")) {
    token = "";
    await handshake();
    res = await send(token);
  }
  const json = await res.json();
  if (!res.ok || json.ok === false) {
    const error = new Error(json.error?.message || `HTTP ${res.status}`);
    error.code = json.error?.code || `HTTP_${res.status}`;
    error.details = json.error?.details || null;
    // 记下真实状态码：聊天类接口在插件侧会返回 501，调用方要靠它换成引导文案而不是抛看不懂的报错。
    error.httpStatus = res.status;
    throw error;
  }
  return json;
}

// 插件不提供加载项内聊天，这几个接口固定 501。给用户一句能照做的提示，别把 HTTP 501 原样甩出来。

const CHAT_UNAVAILABLE_HINT = "此功能由 DSH 对话提供，请在对话里直接说";

function isChatUnavailable(error) {
  return Number(error?.httpStatus) === 501;
}

function isRecoverableSessionError(error) {
  return ["SESSION_NOT_FOUND", "INVALID_SESSION_TOKEN"].includes(error?.code);
}

// 未保存文档没有路径也没有网址，光靠文档名服务端不认（"文档身份无效"）。
// 跟 WPS 侧一样给每个文档一个稳定键：优先存进文档自身的设置里，随文件走；
// 存不了就退到内存里的随机键，至少保证本次打开期间身份稳定。
const OFFICE_RUNTIME_SETTING = "connectorSuiteDshRuntimeKey";
let officeRuntimeKeyCache = "";

function newOfficeRuntimeKey() {
  return `runtime-${crypto.randomUUID()}`;
}

async function readOfficeRuntimeKey() {
  if (officeRuntimeKeyCache) return officeRuntimeKeyCache;
  try {
    const settings = Office.context?.document?.settings;
    if (!settings) throw new Error("document settings unavailable");
    const existing = settings.get(OFFICE_RUNTIME_SETTING);
    if (existing) {
      officeRuntimeKeyCache = String(existing);
      return officeRuntimeKeyCache;
    }
    const created = newOfficeRuntimeKey();
    settings.set(OFFICE_RUNTIME_SETTING, created);
    await new Promise((resolve, reject) => {
      settings.saveAsync((result) => {
        const failed = result?.status === Office.AsyncResultStatus?.Failed;
        if (failed) reject(new Error(result?.error?.message || "save failed"));
        else resolve();
      });
    });
    officeRuntimeKeyCache = created;
    return officeRuntimeKeyCache;
  } catch (error) {
    log("runtime key unavailable", { message: error?.message || String(error) });
    officeRuntimeKeyCache = newOfficeRuntimeKey();
    return officeRuntimeKeyCache;
  }
}

// 与服务端 sessionStore.js hashKey、加载项 wpsConnectorHash 同一套 FNV-1a，
// 保证同一个文档每次都算出同一个会话号。
function officeHash(text) {
  let hash = 2166136261;
  for (let i = 0; i < text.length; i += 1) {
    hash ^= text.charCodeAt(i);
    hash = Math.imul(hash, 16777619);
  }
  return (hash >>> 0).toString(36);
}

/** 文档键：已保存用路径/网址，未保存用 runtime 键。不带宿主前缀，服务端会按需剥。 */
function officeDocumentKey(identity) {
  if (!identity) return "";
  return identity.fullPath || identity.url || identity.runtimeKey || "";
}

async function readDocumentIdentity() {
  const runtimeKey = await readOfficeRuntimeKey();
  if (host === "Excel") {
    return Excel.run(async (context) => {
      const workbook = context.workbook;
      workbook.load("name");
      await context.sync();
      const name = workbook.name || "Excel Workbook";
      const url = Office.context?.document?.url || "";
      return { host: "Excel", name, title: name, url, fullPath: url, windowTitle: name, runtimeKey };
    });
  }
  if (host === "Word") {
    return Word.run(async (context) => {
      const properties = context.document.properties;
      properties.load("title");
      await context.sync();
      const title = properties.title || "";
      const url = Office.context?.document?.url || "";
      const nameFromUrl = url ? decodeURIComponent(url.split(/[\\/]/).pop() || "") : "";
      // 不再用 document.title 兜底：那是任务窗格页面的标题，不是文档名。
      const name = nameFromUrl || title || "Word Document";
      return { host: "Word", name, title, url, fullPath: url, windowTitle: name, runtimeKey };
    });
  }
  return { host, name: "Office Document", title: "", url: "", fullPath: "", windowTitle: "Office Document", runtimeKey };
}

function capabilitiesForHost() {
  if (host === "Excel") {
    return [
      "office.hide_taskpane",
      "excel.read_selection",
      "excel.select_range",
      "excel.list_worksheets",
      "excel.add_worksheet",
      "excel.rename_worksheet",
      "excel.delete_worksheet",
      "excel.read_range",
      "excel.ensure_named_range_anchor",
      "excel.read_named_range",
      "excel.write_range",
      "excel.format_range",
      "excel.merge_cells",
      "excel.unmerge_cells",
      "excel.read_merged_cells",
      "excel.get_column_widths",
      "excel.autofit_columns",
      "excel.apply_report_table_preset",
      "excel.list_tables",
      "excel.add_table",
      "excel.format_table",
      "excel.delete_table",
      "excel.add_comment",
      "excel.add_image",
      "excel.format_image",
      "excel.delete_image",
      "excel.clear_range",
      "excel.insert_range",
      "excel.delete_range",
      "excel.set_data_validation",
      "excel.get_data_validation",
      "excel.list_comments",
      "excel.read_used_range",
      "excel.find_cells",
      "excel.write_blocks",
    ];
  }
  if (host === "Word") {
    return [
      "office.hide_taskpane",
      "word.read_selection",
      "word.read_document_identity",
      "word.insert_text",
      "word.add_comment",
      "word.add_comment_to_range",
      "word.find_text",
      "word.replace_text_tracked",
      "word.replace_text_batch",
      "word.read_comments",
      "word.read_revisions",
      "word.read_tables",
      "word.select_table",
      "word.read_table_style",
      "word.apply_table_settings",
      "word.format_tables",
      "word.copy_table_style",
      "word.read_document_structure",
      "word.insert_table",
      "word.replace_table_values",
      "word.ensure_table_sync_anchor",
      "word.resolve_table_sync_anchor",
      "word.insert_image",
      "word.format_image",
      "word.delete_image",
      "word.format_table",
      "word.merge_table_cells",
      "word.unmerge_table_cells",
      "word.read_merged_cells",
      "word.set_paragraph",
      "word.format_paragraphs",
      "word.apply_document_preset",
      "word.format_news_article",
      "word.apply_style",
      "word.format_selection",
    ];
  }
  return [];
}

async function excelReadSelection() {
  return Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load(["address", "values", "formulas", "numberFormat", "text", "rowCount", "columnCount"]);
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    await context.sync();
    return {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      values: range.values,
      formulas: range.formulas,
      numberFormats: range.numberFormat,
      text: range.text,
    };
  });
}

async function excelSelectRange(input = {}) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    const range = sheet.getRange(input.address);
    range.load(["address", "rowCount", "columnCount"]);
    sheet.activate();
    range.select();
    await context.sync();
    return {
      host: "Excel",
      selected: true,
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
    };
  });
}

async function excelListWorksheets() {
  return Excel.run(async (context) => {
    const sheets = context.workbook.worksheets;
    const activeSheet = context.workbook.worksheets.getActiveWorksheet();
    sheets.load("items/name,items/position,items/visibility");
    activeSheet.load("name");
    await context.sync();
    return {
      host: "Excel",
      activeSheetName: activeSheet.name,
      worksheetCount: sheets.items.length,
      worksheets: sheets.items.map((sheet) => ({
        name: sheet.name,
        position: sheet.position,
        visibility: sheet.visibility,
        active: sheet.name === activeSheet.name,
      })),
    };
  });
}

async function excelAddWorksheet(input) {
  return Excel.run(async (context) => {
    const requestedName = String(input.name || input.sheetName || "").trim();
    const sheet = requestedName
      ? context.workbook.worksheets.add(requestedName)
      : context.workbook.worksheets.add();
    if (input.activate) sheet.activate();
    sheet.load(["name", "position", "visibility"]);
    await context.sync();
    return {
      host: "Excel",
      added: true,
      sheetName: sheet.name,
      requestedName,
      position: sheet.position,
      visibility: sheet.visibility,
      activated: Boolean(input.activate),
    };
  });
}

async function excelRenameWorksheet(input) {
  return Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getItem(input.oldName);
    sheet.name = input.newName;
    if (input.activate) sheet.activate();
    sheet.load(["name", "position", "visibility"]);
    await context.sync();
    return {
      host: "Excel",
      renamed: true,
      oldName: input.oldName,
      sheetName: sheet.name,
      position: sheet.position,
      visibility: sheet.visibility,
      activated: Boolean(input.activate),
    };
  });
}

async function excelDeleteWorksheet(input) {
  return Excel.run(async (context) => {
    const sheetName = String(input.sheetName || "").trim();
    if (!sheetName) throw new Error("sheetName is required.");
    const sheets = context.workbook.worksheets;
    sheets.load("items/name");
    await context.sync();
    const existing = sheets.items.find((sheet) => sheet.name === sheetName);
    if (!existing) {
      const error = new Error(`Worksheet not found: ${sheetName}`);
      error.code = "WORKSHEET_NOT_FOUND";
      error.details = { sheetName, worksheetCount: sheets.items.length };
      throw error;
    }
    if (sheets.items.length <= 1) {
      const error = new Error("Cannot delete the last worksheet in a workbook.");
      error.code = "CANNOT_DELETE_LAST_WORKSHEET";
      error.details = { sheetName, remainingWorksheetCount: sheets.items.length };
      throw error;
    }
    existing.delete();
    sheets.load("items/name");
    await context.sync();
    return {
      host: "Excel",
      deleted: true,
      sheetName,
      remainingWorksheetCount: sheets.items.length,
      worksheets: sheets.items.map((sheet) => sheet.name),
    };
  });
}

async function excelReadRange(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    range.load(["address", "values", "formulas", "numberFormat", "text", "rowCount", "columnCount"]);
    const formatWarnings = [];
    let loadedBorders = {};
    if (input.includeFormats) {
      loadedBorders = loadRangeFormats(range, formatWarnings);
    }
    sheet.load("name");
    await context.sync();
    const output = {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      values: range.values,
      formulas: range.formulas,
      numberFormats: range.numberFormat,
      text: range.text,
    };
    if (input.includeFormats) {
      output.formats = readRangeFormats(range, loadedBorders, formatWarnings);
      output.format = output.formats;
      if (formatWarnings.length) output.formatWarnings = formatWarnings;
    }
    return output;
  });
}

function normalizeSyncAnchorName(value = "") {
  const cleaned = String(value || "").trim().replace(/[^A-Za-z0-9_]/g, "_");
  const suffix = cleaned.replace(/^OCSYNC_/i, "").slice(0, 48) || crypto.randomUUID().replaceAll("-", "").slice(0, 18);
  return `OCSYNC_${suffix}`;
}

async function excelEnsureNamedRangeAnchor(input = {}) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    range.load(["address", "rowCount", "columnCount"]);
    sheet.load("name");
    await context.sync();

    const anchorName = normalizeSyncAnchorName(input.anchorName);
    const existing = context.workbook.names.getItemOrNullObject(anchorName);
    existing.load(["name", "formula", "visible", "isNullObject"]);
    await context.sync();
    let reused = !existing.isNullObject;
    let namedItem = existing;
    if (existing.isNullObject) {
      namedItem = context.workbook.names.add(anchorName, range, "Connector Suite DSH Excel-Word sync anchor");
      try {
        namedItem.visible = false;
      } catch {
        // Some Excel hosts do not expose hidden workbook names.
      }
      namedItem.load(["name", "formula", "visible"]);
      await context.sync();
      reused = false;
    }
    return {
      host: "Excel",
      anchorName: namedItem.name || anchorName,
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      formula: namedItem.formula || "",
      visible: typeof namedItem.visible === "boolean" ? namedItem.visible : null,
      reused,
    };
  });
}

async function excelReadNamedRange(input = {}) {
  return Excel.run(async (context) => {
    const namedItem = context.workbook.names.getItem(input.anchorName);
    namedItem.load(["name", "formula"]);
    const range = namedItem.getRange();
    range.load(["address", "values", "formulas", "numberFormat", "text", "rowCount", "columnCount"]);
    const sheet = range.worksheet;
    sheet.load("name");
    await context.sync();
    return {
      host: "Excel",
      anchorName: namedItem.name,
      formula: namedItem.formula,
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      values: range.values,
      formulas: range.formulas,
      numberFormats: range.numberFormat,
      text: range.text,
    };
  });
}

function safeReadProperty(target, property, warnings, label = property) {
  try {
    return target?.[property];
  } catch (error) {
    warnings?.push(`${label}: ${error.message}`);
    return undefined;
  }
}

function readBorder(border, warnings, label = "border") {
  if (!border) return null;
  return {
    style: safeReadProperty(border, "style", warnings, `${label}.style`),
    color: safeReadProperty(border, "color", warnings, `${label}.color`),
    weight: safeReadProperty(border, "weight", warnings, `${label}.weight`),
  };
}

function readRangeFormats(range, loadedBorders, warnings = []) {
  return {
    fillColor: safeReadProperty(range.format.fill, "color", warnings, "fill.color"),
    fontColor: safeReadProperty(range.format.font, "color", warnings, "font.color"),
    bold: safeReadProperty(range.format.font, "bold", warnings, "font.bold"),
    fontName: safeReadProperty(range.format.font, "name", warnings, "font.name"),
    fontSize: safeReadProperty(range.format.font, "size", warnings, "font.size"),
    horizontalAlignment: safeReadProperty(range.format, "horizontalAlignment", warnings, "horizontalAlignment"),
    verticalAlignment: safeReadProperty(range.format, "verticalAlignment", warnings, "verticalAlignment"),
    wrapText: safeReadProperty(range.format, "wrapText", warnings, "wrapText"),
    rowHeight: safeReadProperty(range.format, "rowHeight", warnings, "rowHeight"),
    columnWidth: safeReadProperty(range.format, "columnWidth", warnings, "columnWidth"),
    borders: {
      top: readBorder(loadedBorders[Excel.BorderIndex.edgeTop], warnings, "border.top"),
      bottom: readBorder(loadedBorders[Excel.BorderIndex.edgeBottom], warnings, "border.bottom"),
      left: readBorder(loadedBorders[Excel.BorderIndex.edgeLeft], warnings, "border.left"),
      right: readBorder(loadedBorders[Excel.BorderIndex.edgeRight], warnings, "border.right"),
      insideHorizontal: readBorder(loadedBorders[Excel.BorderIndex.insideHorizontal], warnings, "border.insideHorizontal"),
      insideVertical: readBorder(loadedBorders[Excel.BorderIndex.insideVertical], warnings, "border.insideVertical"),
    },
  };
}

function loadRangeFormats(range, warnings = []) {
  const loadedBorders = {};
  try {
    range.format.load([
      "horizontalAlignment",
      "verticalAlignment",
      "wrapText",
      "columnWidth",
      "rowHeight",
    ]);
  } catch (error) {
    warnings.push(`range.format: ${formatOfficeError(error)}`);
  }
  try {
    range.format.fill.load("color");
  } catch (error) {
    warnings.push(`range.format.fill: ${formatOfficeError(error)}`);
  }
  try {
    range.format.font.load(["color", "bold", "name", "size"]);
  } catch (error) {
    warnings.push(`range.format.font: ${formatOfficeError(error)}`);
  }
  for (const borderId of [
    Excel.BorderIndex.edgeTop,
    Excel.BorderIndex.edgeBottom,
    Excel.BorderIndex.edgeLeft,
    Excel.BorderIndex.edgeRight,
    Excel.BorderIndex.insideHorizontal,
    Excel.BorderIndex.insideVertical,
  ]) {
    try {
      loadedBorders[borderId] = range.format.borders.getItem(borderId);
      loadedBorders[borderId].load(["style", "color", "weight"]);
    } catch (error) {
      warnings.push(`border.${borderId}: ${formatOfficeError(error)}`);
    }
  }
  return loadedBorders;
}

function parseWorksheetAddress(address = "") {
  const text = String(address || "");
  const bangIndex = text.lastIndexOf("!");
  const localAddress = bangIndex >= 0 ? text.slice(bangIndex + 1) : text;
  const cellAddress = localAddress.split(":")[0].replace(/\$/g, "");
  const match = /^([A-Z]+)(\d+)$/i.exec(cellAddress);
  if (!match) return { startColumnIndex: 0, startRowIndex: 0 };
  let column = 0;
  for (const char of match[1].toUpperCase()) {
    column = column * 26 + (char.charCodeAt(0) - 64);
  }
  return { startColumnIndex: column - 1, startRowIndex: Number(match[2]) - 1 };
}

function columnNameFromIndex(index) {
  let n = Number(index) + 1;
  let name = "";
  while (n > 0) {
    const remainder = (n - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name;
}

function cellAddressFromIndexes(rowIndex, columnIndex) {
  return `${columnNameFromIndex(columnIndex)}${rowIndex + 1}`;
}

function sheetNameFromRangeAddress(address) {
  const text = String(address || "");
  const bangIndex = text.lastIndexOf("!");
  if (bangIndex < 0) return "";
  return text.slice(0, bangIndex).replace(/^'|'$/g, "");
}

function classifyExcelAddress(address, rowCount, columnCount) {
  const localAddress = String(address || "").split("!").pop() || "";
  const compact = localAddress.replace(/\$/g, "");
  const isEntireColumn = /^[A-Z]+:[A-Z]+$/i.test(compact);
  const isEntireRow = /^\d+:\d+$/.test(compact);
  return {
    isEntireColumn,
    isEntireRow,
    addressType: isEntireColumn ? "entireColumn" : isEntireRow ? "entireRow" : "range",
    fullGridRowCount: rowCount,
    fullGridColumnCount: columnCount,
  };
}

function normalizeRangeAddressKey(sheetName, address) {
  const rawAddress = String(address || "").replace(/\$/g, "").trim();
  const localAddress = rawAddress.includes("!") ? rawAddress.split("!").pop() : rawAddress;
  return `${String(sheetName || "").replace(/^'|'$/g, "").trim()}!${localAddress}`.toLowerCase();
}

function clonePlain(value) {
  if (value === undefined) return undefined;
  try {
    return JSON.parse(JSON.stringify(value));
  } catch {
    return value;
  }
}

function rememberExcelDataValidation(sheetName, address, input = {}) {
  if (!sheetName || !address) return;
  const key = normalizeRangeAddressKey(sheetName, address);
  if (input.clear) {
    excelDataValidationCache.delete(key);
    return;
  }
  excelDataValidationCache.set(key, {
    rule: clonePlain(input.rule),
    prompt: clonePlain(input.prompt),
    errorAlert: clonePlain(input.errorAlert),
    ignoreBlanks: input.ignoreBlanks,
    cachedAt: new Date().toISOString(),
    source: "office-connector-last-set",
  });
}

function getRememberedExcelDataValidation(sheetName, address) {
  return excelDataValidationCache.get(normalizeRangeAddressKey(sheetName, address))
    || excelDataValidationCache.get(normalizeRangeAddressKey(sheetName, String(address || "").split("!").pop()));
}

function imageBase64FromInput(input = {}) {
  const raw = input.dataUrl || input.base64 || "";
  const text = String(raw || "").trim();
  if (!text) {
    const error = new Error("image base64 or dataUrl is required.");
    error.code = "IMAGE_DATA_REQUIRED";
    throw error;
  }
  const commaIndex = text.indexOf(",");
  const base64 = /^data:image\/[^;]+;base64,/i.test(text) && commaIndex >= 0
    ? text.slice(commaIndex + 1)
    : text;
  if (!base64 || !/^[A-Za-z0-9+/=\s_-]+$/.test(base64)) {
    const error = new Error("image data must be raw base64 or a data:image/*;base64 data URL.");
    error.code = "INVALID_IMAGE_DATA";
    throw error;
  }
  return base64.replace(/\s+/g, "");
}

function applyImageShapeProperties(shape, input = {}, applied = [], unsupported = [], warnings = []) {
  if (typeof input.left === "number") {
    try {
      shape.left = input.left;
      applied.push("left");
    } catch (error) {
      warnings.push(`left: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.top === "number") {
    try {
      shape.top = input.top;
      applied.push("top");
    } catch (error) {
      warnings.push(`top: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.width === "number") {
    try {
      shape.width = input.width;
      applied.push("width");
    } catch (error) {
      warnings.push(`width: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.height === "number") {
    try {
      shape.height = input.height;
      applied.push("height");
    } catch (error) {
      warnings.push(`height: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.lockAspectRatio === "boolean") {
    try {
      shape.lockAspectRatio = input.lockAspectRatio;
      applied.push("lockAspectRatio");
    } catch (error) {
      unsupported.push("lockAspectRatio");
      warnings.push(`lockAspectRatio: ${formatOfficeError(error)}`);
    }
  }
}

function matrixSize(matrix) {
  if (!Array.isArray(matrix)) return null;
  return {
    rows: matrix.length,
    columns: matrix.reduce((max, row) => Math.max(max, Array.isArray(row) ? row.length : 0), 0),
  };
}

function assertMatrixFits(label, matrix, range, input = {}) {
  const size = matrixSize(matrix);
  if (!size) return;
  if (size.rows !== range.rowCount || size.columns !== range.columnCount) {
    const error = new Error(`${label} size ${size.rows}x${size.columns} does not match target range ${range.rowCount}x${range.columnCount}.`);
    error.code = "RANGE_SIZE_MISMATCH";
    error.details = {
      label,
      expectedRows: range.rowCount,
      expectedCols: range.columnCount,
      actualRows: size.rows,
      actualCols: size.columns,
      address: range.address || input.address || "",
      sheetName: input.sheetName || "",
    };
    throw error;
  }
}

function isFilledCell(value, formula, text) {
  return value !== null && value !== undefined && value !== "" || formula !== null && formula !== undefined && formula !== "" || text !== null && text !== undefined && text !== "";
}

function countNonEmptyCells(range) {
  let count = 0;
  for (let rowIndex = 0; rowIndex < range.rowCount; rowIndex += 1) {
    for (let columnIndex = 0; columnIndex < range.columnCount; columnIndex += 1) {
      const value = range.values?.[rowIndex]?.[columnIndex];
      const formula = range.formulas?.[rowIndex]?.[columnIndex];
      const text = range.text?.[rowIndex]?.[columnIndex];
      if (isFilledCell(value, formula, text)) count += 1;
    }
  }
  return count;
}

function collectFormulaCells(formulas) {
  const cells = [];
  if (!Array.isArray(formulas)) return cells;
  for (let rowIndex = 0; rowIndex < formulas.length; rowIndex += 1) {
    const row = Array.isArray(formulas[rowIndex]) ? formulas[rowIndex] : [];
    for (let columnIndex = 0; columnIndex < row.length; columnIndex += 1) {
      const formula = row[columnIndex];
      if (typeof formula === "string" && formula.trim() !== "") {
        cells.push({ rowIndex, columnIndex, formula });
      }
    }
  }
  return cells;
}

function writeFormulaCells(range, formulas) {
  const cells = collectFormulaCells(formulas);
  if (cells.length) {
    const size = matrixSize(formulas);
    // Dense formula matrix: assign the whole rectangle once instead of one proxy per cell.
    if (size && range.rowCount === size.rows && range.columnCount === size.columns
      && cells.length === range.rowCount * range.columnCount) {
      range.formulas = formulas;
      return cells.length;
    }
  }
  for (const cell of cells) {
    range.getCell(cell.rowIndex, cell.columnIndex).formulas = [[cell.formula]];
  }
  return cells.length;
}

function writeFormulaRanges(sheet, formulaRanges = []) {
  let written = 0;
  for (const item of formulaRanges) {
    if (!item?.address || !Array.isArray(item.formulas)) continue;
    const formulaRange = sheet.getRange(item.address);
    written += writeFormulaCells(formulaRange, item.formulas);
  }
  return written;
}

async function previewWriteRange(range, input, sheet) {
  range.load(["address", "values", "formulas", "text", "rowCount", "columnCount"]);
  const formulaTargets = [];
  if (sheet && Array.isArray(input.formulaRanges)) {
    for (const item of input.formulaRanges) {
      if (!item?.address || !Array.isArray(item.formulas)) continue;
      const target = sheet.getRange(item.address);
      target.load(["address", "rowCount", "columnCount"]);
      const cells = collectFormulaCells(item.formulas).map((cell) => {
        const targetCell = target.getCell(cell.rowIndex, cell.columnIndex);
        targetCell.load(["values", "formulas", "text", "rowCount", "columnCount"]);
        return { ...cell, targetCell };
      });
      formulaTargets.push({ target, cells });
    }
  }
  await range.context.sync();
  if (input.values) assertMatrixFits("values", input.values, range, input);
  if (input.formulas) assertMatrixFits("formulas", input.formulas, range, input);
  for (const { target, cells } of formulaTargets) {
    for (const cell of cells) {
      if (cell.rowIndex >= target.rowCount || cell.columnIndex >= target.columnCount) {
        const error = new Error(`formulaRanges cell exceeds target range ${target.address}.`);
        error.code = "RANGE_SIZE_MISMATCH";
        throw error;
      }
    }
  }
  const formulaRangeNonEmptyCellCount = formulaTargets.reduce((sum, item) => sum + item.cells.reduce((n, cell) => n + countNonEmptyCells(cell.targetCell), 0), 0);
  const preview = {
    address: range.address,
    rowCount: range.rowCount,
    columnCount: range.columnCount,
    nonEmptyCellCount: countNonEmptyCells(range),
    valuesSize: matrixSize(input.values),
    formulasSize: matrixSize(input.formulas),
    formulaCellCount: collectFormulaCells(input.formulas).length,
    formulaRangeCount: Array.isArray(input.formulaRanges) ? input.formulaRanges.length : 0,
    formulaRangeNonEmptyCellCount,
    previewOnly: Boolean(input.previewOnly),
  };
  preview.willOverwrite = preview.nonEmptyCellCount > 0 || formulaRangeNonEmptyCellCount > 0;
  return preview;
}

async function excelWriteRangeConfirmedFast(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    if (input.values) range.values = input.values;
    if (input.numberFormats) range.numberFormat = input.numberFormats;
    const formulaCellsWritten = writeFormulaCells(range, input.formulas);
    const formulaRangesWritten = writeFormulaRanges(sheet, input.formulaRanges);
    sheet.load("name");
    range.load(["address", "rowCount", "columnCount"]);
    await context.sync();
    return {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      written: true,
      overwrittenCellCount: null,
      overwriteConfirmed: true,
      formulaCellsWritten,
      formulaRangesWritten,
      fastPath: "confirmed-single-sync",
    };
  });
}

async function excelWriteRange(input) {
  if (!input.previewOnly && input.overwriteConfirmed === true) return excelWriteRangeConfirmedFast(input);
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    const preview = await previewWriteRange(range, input, sheet);
    if (input.previewOnly) {
      return {
        host: "Excel",
        sheetName: input.sheetName || "active",
        ...preview,
        written: false,
      };
    }
    if (preview.willOverwrite && input.overwriteConfirmed !== true) {
      throw new Error(`Target ranges contain non-empty cells (${preview.nonEmptyCellCount} in the main range, ${preview.formulaRangeNonEmptyCellCount} in formulaRanges). Set overwriteConfirmed=true to write.`);
    }
    if (input.values) range.values = input.values;
    if (input.numberFormats) range.numberFormat = input.numberFormats;
    const formulaCellsWritten = writeFormulaCells(range, input.formulas);
    const formulaRangesWritten = writeFormulaRanges(sheet, input.formulaRanges);
    range.load(["address", "rowCount", "columnCount"]);
    await context.sync();
    return {
      host: "Excel",
      sheetName: input.sheetName || "active",
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      written: true,
      overwrittenCellCount: preview.nonEmptyCellCount,
      formulaCellsWritten,
      formulaRangesWritten,
    };
  });
}

function excelUiColumnWidthToOfficeJs(width) {
  if (typeof width !== "number" || !Number.isFinite(width)) return undefined;
  return Math.max(0, width * 7 + 5);
}

function officeJsColumnWidthToExcelUi(width) {
  if (typeof width !== "number" || !Number.isFinite(width)) return undefined;
  return Math.max(0, (width - 5) / 7);
}

function resolveColumnWidth(input = {}) {
  if (typeof input.columnWidth !== "number") return null;
  const unit = input.columnWidthUnit || "excelUi";
  if (unit === "officeJs") return { inputColumnWidth: input.columnWidth, columnWidthUnit: unit, appliedColumnWidth: input.columnWidth };
  if (unit === "auto") return { inputColumnWidth: input.columnWidth, columnWidthUnit: unit, appliedColumnWidth: input.columnWidth };
  return { inputColumnWidth: input.columnWidth, columnWidthUnit: "excelUi", appliedColumnWidth: excelUiColumnWidthToOfficeJs(input.columnWidth) };
}

function rangeLocalAddress(address = "") {
  return String(address || "").split("!").pop().replace(/\$/g, "");
}

function parseColumnName(name = "") {
  let column = 0;
  for (const char of String(name || "").toUpperCase()) {
    if (char < "A" || char > "Z") continue;
    column = column * 26 + (char.charCodeAt(0) - 64);
  }
  return Math.max(0, column - 1);
}

function parseExcelRangeBounds(address = "", rowCount = 1, columnCount = 1) {
  const local = rangeLocalAddress(address);
  const [startRaw, endRaw = startRaw] = local.split(":");
  const startCell = /^([A-Z]+)(\d+)$/i.exec(startRaw || "");
  const endCell = /^([A-Z]+)(\d+)$/i.exec(endRaw || "");
  const startColumnOnly = /^([A-Z]+)$/i.exec(startRaw || "");
  const endColumnOnly = /^([A-Z]+)$/i.exec(endRaw || "");
  const startRowOnly = /^(\d+)$/.exec(startRaw || "");
  const endRowOnly = /^(\d+)$/.exec(endRaw || "");
  if (startCell) {
    const startColumnIndex = parseColumnName(startCell[1]);
    const startRowIndex = Number(startCell[2]) - 1;
    return {
      startColumnIndex,
      endColumnIndex: endCell ? parseColumnName(endCell[1]) : startColumnIndex + columnCount - 1,
      startRowIndex,
      endRowIndex: endCell ? Number(endCell[2]) - 1 : startRowIndex + rowCount - 1,
    };
  }
  if (startColumnOnly) {
    return {
      startColumnIndex: parseColumnName(startColumnOnly[1]),
      endColumnIndex: endColumnOnly ? parseColumnName(endColumnOnly[1]) : parseColumnName(startColumnOnly[1]) + columnCount - 1,
      startRowIndex: 0,
      endRowIndex: Math.max(0, rowCount - 1),
    };
  }
  if (startRowOnly) {
    return {
      startColumnIndex: 0,
      endColumnIndex: Math.max(0, columnCount - 1),
      startRowIndex: Number(startRowOnly[1]) - 1,
      endRowIndex: endRowOnly ? Number(endRowOnly[1]) - 1 : Number(startRowOnly[1]) + rowCount - 2,
    };
  }
  return { startColumnIndex: 0, endColumnIndex: Math.max(0, columnCount - 1), startRowIndex: 0, endRowIndex: Math.max(0, rowCount - 1) };
}

function normalizeColumnToken(token) {
  if (typeof token === "number") return columnNameFromIndex(token);
  return String(token || "").replace(/\$/g, "").trim().toUpperCase();
}

function buildColumnRoleMap(input = {}, bounds = {}) {
  const rules = input.perColumnRules || {};
  const map = new Map();
  const setRole = (columns, role) => {
    const list = Array.isArray(columns) ? columns : typeof columns === "string" ? columns.split(/[,，]/) : [];
    for (const item of list) {
      const col = normalizeColumnToken(item);
      if (col) map.set(col, role);
    }
  };
  setRole(rules.amountColumns || input.amountColumns, "amount");
  setRole(rules.percentColumns || input.percentColumns, "percent");
  setRole(rules.remarkColumns || input.remarkColumns, "remark");
  setRole(rules.textColumns || input.textColumns, "text");
  setRole(rules.projectColumns || rules.itemColumns, "project");
  for (const [key, value] of Object.entries(rules)) {
    if (/^[A-Z]+$/i.test(key) && typeof value === "string") map.set(key.toUpperCase(), value);
  }
  if (!map.size && Number.isFinite(bounds.startColumnIndex)) map.set(columnNameFromIndex(bounds.startColumnIndex), "project");
  return map;
}

function detectColumnRole(columnName, values = [], explicitRole = "") {
  if (explicitRole) return explicitRole;
  const samples = values.map((value) => String(value ?? "").trim()).filter(Boolean);
  const joined = samples.join(" ");
  const numericCount = samples.filter((item) => /^-?[\d,]+(\.\d+)?$/.test(item.replace(/[()]/g, ""))).length;
  if (/备注|说明|注释|原因|调整说明/.test(joined)) return "remark";
  if (/%|比例|率/.test(joined)) return "percent";
  if (/金额|余额|资产|负债|收入|费用|利润|现金|净额|本期|上期|期末|期初/.test(joined) || numericCount >= Math.max(2, samples.length * 0.45)) return "amount";
  if (/项目|科目|名称|类别/.test(joined)) return "project";
  return "text";
}

function textVisualLength(value) {
  const text = String(value ?? "");
  let length = 0;
  for (const char of text) length += /[\u4e00-\u9fff]/.test(char) ? 2 : 1;
  return length;
}

function widthBoundsForRole(role, mode = "report", input = {}) {
  const base = {
    amount: [12, mode === "compact" ? 16 : 18],
    percent: [9, 12],
    remark: [20, mode === "compact" ? 32 : 42],
    project: [18, mode === "compact" ? 30 : 38],
    text: [12, mode === "compact" ? 24 : 32],
  }[role] || [10, 28];
  const min = Number(input.minColumnWidth || base[0]);
  const max = Number(input.maxColumnWidth || base[1]);
  return { minWidth: Math.min(min, max), maxWidth: Math.max(min, max) };
}

function recommendedWidthForColumn(role, maxTextLength, mode = "report", input = {}) {
  const { minWidth, maxWidth } = widthBoundsForRole(role, mode, input);
  const multiplier = role === "amount" ? 1.05 : role === "percent" ? 0.9 : role === "remark" ? 0.82 : 0.9;
  const raw = Math.ceil(maxTextLength * multiplier + 2);
  return Math.max(minWidth, Math.min(maxWidth, raw));
}

function columnValues(matrix, columnIndex, maxRows = 200) {
  const output = [];
  for (let rowIndex = 0; rowIndex < Math.min(matrix.length, maxRows); rowIndex += 1) output.push(matrix[rowIndex]?.[columnIndex]);
  return output;
}

function textMatrixHasHashes(matrix = []) {
  return matrix.some((row) => Array.isArray(row) && row.some((cell) => String(cell || "").includes("###")));
}

function applyExcelBorder(range, style = Excel.BorderLineStyle.continuous, color = "#808080") {
  const borderIds = [
    Excel.BorderIndex.edgeTop,
    Excel.BorderIndex.edgeBottom,
    Excel.BorderIndex.edgeLeft,
    Excel.BorderIndex.edgeRight,
    Excel.BorderIndex.insideHorizontal,
    Excel.BorderIndex.insideVertical,
  ];
  for (const borderId of borderIds) {
    const border = range.format.borders.getItem(borderId);
    border.style = style;
    border.color = color;
  }
}

async function excelFormatRange(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);

    if (input.fillColor) range.format.fill.color = input.fillColor;
    if (input.fontColor) range.format.font.color = input.fontColor;
    if (input.fontName) range.format.font.name = input.fontName;
    if (typeof input.fontSize === "number") range.format.font.size = input.fontSize;
    if (typeof input.bold === "boolean") range.format.font.bold = input.bold;
    if (input.horizontalAlignment) range.format.horizontalAlignment = input.horizontalAlignment;
    if (input.verticalAlignment) range.format.verticalAlignment = input.verticalAlignment;
    if (typeof input.wrapText === "boolean") range.format.wrapText = input.wrapText;
    if (typeof input.rowHeight === "number") range.format.rowHeight = input.rowHeight;
    const columnWidthInfo = resolveColumnWidth(input);
    if (columnWidthInfo) range.format.columnWidth = columnWidthInfo.appliedColumnWidth;
    if (input.numberFormat) range.numberFormat = input.numberFormat;
    if (input.merge === true) range.merge(false);
    if (input.merge === false || input.unmerge === true) range.unmerge();

    if (input.borderStyle || input.borderColor) {
      const borderIds = [
        Excel.BorderIndex.edgeTop,
        Excel.BorderIndex.edgeBottom,
        Excel.BorderIndex.edgeLeft,
        Excel.BorderIndex.edgeRight,
        Excel.BorderIndex.insideHorizontal,
        Excel.BorderIndex.insideVertical,
      ];
      for (const borderId of borderIds) {
        const border = range.format.borders.getItem(borderId);
        if (input.borderStyle) border.style = input.borderStyle;
        if (input.borderColor) border.color = input.borderColor;
      }
    }

    if (input.autofitColumns) range.format.autofitColumns();
    if (input.autofitRows) range.format.autofitRows();
    if (input.autoFilter) sheet.autoFilter.apply(range);
    if (input.formatAsTable) {
      const table = sheet.tables.add(range, Boolean(input.tableHasHeaders ?? true));
      if (typeof input.tableName === "string" && input.tableName.trim()) table.name = input.tableName.trim();
      if (typeof input.tableStyle === "string" && input.tableStyle.trim()) table.style = input.tableStyle.trim();
    }
    if (Object.prototype.hasOwnProperty.call(input, "freezePanes")) {
      if (input.freezePanes === true) sheet.freezePanes.freezeAt(range);
      else if (input.freezePanes === "none" || input.freezePanes === false) sheet.freezePanes.unfreeze();
    }

    range.load(["address", "rowCount", "columnCount"]);
    await context.sync();
    const addressInfo = classifyExcelAddress(range.address, range.rowCount, range.columnCount);
    return {
      host: "Excel",
      sheetName: sheetNameFromRangeAddress(range.address) || input.sheetName || "active",
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      isEntireColumn: addressInfo.isEntireColumn,
      isEntireRow: addressInfo.isEntireRow,
      addressType: addressInfo.addressType,
      inputColumnWidth: columnWidthInfo?.inputColumnWidth,
      columnWidthUnit: columnWidthInfo?.columnWidthUnit,
      appliedColumnWidth: columnWidthInfo?.appliedColumnWidth,
      formatted: true,
    };
  });
}

function excelWorksheetForInput(context, input = {}) {
  return input.sheetName
    ? context.workbook.worksheets.getItem(input.sheetName)
    : context.workbook.worksheets.getActiveWorksheet();
}
function splitExcelAreaAddressList(address = "") {
  const text = String(address || "").trim();
  if (!text) return [];
  const parts = [];
  let current = "";
  let quoted = false;
  for (let index = 0; index < text.length; index += 1) {
    const char = text[index];
    if (char === "'") quoted = !quoted;
    if (char === "," && !quoted) {
      if (current.trim()) parts.push(current.trim());
      current = "";
    } else {
      current += char;
    }
  }
  if (current.trim()) parts.push(current.trim());
  return parts;
}
function parseExcelA1RangeRect(address = "") {
  const raw = String(address || "").trim();
  if (!raw) return null;
  const bangIndex = raw.lastIndexOf("!");
  const local = (bangIndex >= 0 ? raw.slice(bangIndex + 1) : raw).replace(/\$/g, "").replace(/\s+/g, "");
  const pieces = local.split(":");
  const parseCell = (token) => {
    const match = /^([A-Z]+)(\d+)$/i.exec(token);
    if (!match) return null;
    let column = 0;
    for (const char of match[1].toUpperCase()) column = column * 26 + (char.charCodeAt(0) - 64);
    const row = Number(match[2]);
    if (!Number.isFinite(row) || row < 1 || column < 1) return null;
    return { row, column };
  };
  const first = parseCell(pieces[0]);
  const second = pieces.length > 1 ? parseCell(pieces[1]) : first;
  if (!first || !second) return null;
  const startRow = Math.min(first.row, second.row);
  const endRow = Math.max(first.row, second.row);
  const startColumn = Math.min(first.column, second.column);
  const endColumn = Math.max(first.column, second.column);
  return {
    address: local,
    startRow, startColumn, endRow, endColumn,
    rowSpan: endRow - startRow + 1, columnSpan: endColumn - startColumn + 1,
  };
}
function excelMergedAreasFromRangeAreas(merged, warnings = []) {
  if (!merged || merged.isNullObject) return [];
  const areas = [];
  for (const address of splitExcelAreaAddressList(merged.address || "")) {
    const rect = parseExcelA1RangeRect(address);
    if (rect) areas.push(rect);
    else warnings.push(`无法解析合并区域地址：${address}`);
  }
  areas.sort((a, b) => (a.startRow - b.startRow) || (a.startColumn - b.startColumn));
  return areas;
}
function excelRectsOverlap(a = {}, b = {}) {
  return Number(a.startRow) <= Number(b.endRow) && Number(a.endRow) >= Number(b.startRow)
    && Number(a.startColumn) <= Number(b.endColumn) && Number(a.endColumn) >= Number(b.startColumn);
}
function excelRectsEqual(a = {}, b = {}) {
  return Number(a.startRow) === Number(b.startRow) && Number(a.startColumn) === Number(b.startColumn)
    && Number(a.endRow) === Number(b.endRow) && Number(a.endColumn) === Number(b.endColumn);
}
async function excelReadMergedCells(input = {}) {
  return Excel.run(async (context) => {
    const sheet = excelWorksheetForInput(context, input);
    const range = input.address ? sheet.getRange(input.address) : sheet.getUsedRange();
    range.load(["address", "rowCount", "columnCount"]);
    if (typeof range.getMergedAreasOrNullObject !== "function") {
      throw excelBatchError("HOST_UNSUPPORTED", "当前 Excel 版本不支持 getMergedAreasOrNullObject（需要 ExcelApi 1.13）。");
    }
    const merged = range.getMergedAreasOrNullObject();
    if (!merged || typeof merged.load !== "function") {
      throw excelBatchError("HOST_UNSUPPORTED", "当前 Excel 版本不支持 getMergedAreasOrNullObject（需要 ExcelApi 1.13）。");
    }
    merged.load(["address", "areaCount"]);
    await context.sync();
    const warnings = [];
    const mergedCells = excelMergedAreasFromRangeAreas(merged, warnings).map((area) => ({
      ...area, rowCount: area.rowSpan, columnCount: area.columnSpan,
    }));
    const scanRect = parseExcelA1RangeRect(String(range.address || input.address || ""));
    const partialMergedCells = scanRect ? mergedCells.filter((area) => !(
      area.startRow >= scanRect.startRow && area.endRow <= scanRect.endRow
      && area.startColumn >= scanRect.startColumn && area.endColumn <= scanRect.endColumn
    )) : [];
    return {
      host: "Excel",
      sheetName: sheetNameFromRangeAddress(range.address) || input.sheetName || "active",
      address: String(range.address || "").replace(/^.*!/, ""),
      indexBase: 1,
      mergedCells,
      count: mergedCells.length,
      mergedCount: mergedCells.length,
      partial: partialMergedCells.length > 0,
      partialCount: partialMergedCells.length,
      partialMergedCells,
      complete: true,
      truncated: false,
      verified: true,
      readMethod: "getMergedAreasOrNullObject",
      warnings,
    };
  });
}
async function excelMergeCells(input = {}) {
  return Excel.run(async (context) => {
    const sheet = excelWorksheetForInput(context, input);
    const inputAddress = String(input.address || "").trim();
    if (!inputAddress) throw excelBatchError("INVALID_ARGUMENT", "excel.merge_cells 需要 address。");
    const range = sheet.getRange(inputAddress);
    range.load(["address", "rowCount", "columnCount", "values"]);
    if (typeof range.getMergedAreasOrNullObject !== "function") {
      throw excelBatchError("HOST_UNSUPPORTED", "当前 Excel 版本不支持 getMergedAreasOrNullObject（需要 ExcelApi 1.13）。");
    }
    const mergedBefore = range.getMergedAreasOrNullObject();
    if (!mergedBefore || typeof mergedBefore.load !== "function") {
      throw excelBatchError("HOST_UNSUPPORTED", "当前 Excel 版本不支持 getMergedAreasOrNullObject（需要 ExcelApi 1.13）。");
    }
    mergedBefore.load(["address", "areaCount"]);
    await context.sync();
    const rect = parseExcelA1RangeRect(range.address || inputAddress);
    if (!rect) throw excelBatchError("INVALID_ARGUMENT", "无法解析 address。", { address: inputAddress });
    if (rect.rowSpan * rect.columnSpan < 2) {
      throw excelBatchError("INVALID_ARGUMENT", "merge_cells 需要至少两个单元格的区域。", { address: rect.address });
    }
    const warnings = [];
    const sheetName = sheetNameFromRangeAddress(range.address) || input.sheetName || "active";
    const beforeAreas = excelMergedAreasFromRangeAreas(mergedBefore, warnings);
    const overlapping = beforeAreas.filter((area) => excelRectsOverlap(area, rect));
    const exact = overlapping.length === 1 && excelRectsEqual(overlapping[0], rect);
    if (overlapping.length && !exact) {
      throw excelBatchError("MERGE_OVERLAP", "请求区域与已有合并区域部分重叠，未尝试合并。", { address: rect.address, overlapping });
    }
    if (exact) {
      let centered = false;
      if (input.center === true) {
        try {
          range.format.horizontalAlignment = "Center";
          range.format.load("horizontalAlignment");
          await context.sync();
          centered = String(range.format.horizontalAlignment || "").toLowerCase() === "center";
        } catch (error) {
          warnings.push(`合并后居中失败：${formatOfficeError(error)}`);
        }
        if (!centered) warnings.push("已请求合并后居中，但回读 horizontalAlignment 未确认为 Center。");
      }
      return {
        host: "Excel", sheetName, address: rect.address, indexBase: 1,
        merged: true, alreadyMerged: true, changed: false, verified: !input.center || centered, centered,
        mergedCells: beforeAreas, count: beforeAreas.length, mergedCount: beforeAreas.length,
        complete: true, truncated: false, readMethod: "getMergedAreasOrNullObject", warnings,
      };
    }
    const values = Array.isArray(range.values) ? range.values : [];
    const nonEmptyCells = [];
    for (let rowIndex = 0; rowIndex < values.length; rowIndex += 1) {
      const row = Array.isArray(values[rowIndex]) ? values[rowIndex] : [];
      for (let columnIndex = 0; columnIndex < row.length; columnIndex += 1) {
        const value = row[columnIndex];
        if (value !== null && value !== undefined && value !== "") {
          nonEmptyCells.push({ row: rect.startRow + rowIndex, column: rect.startColumn + columnIndex, value });
        }
      }
    }
    if (nonEmptyCells.length > 1 && input.allowDataLoss !== true) {
      throw excelBatchError("MERGE_WOULD_DISCARD_VALUES", "目标区域包含多个非空单元格；合并会丢失左上角以外的内容。如需强制合并，请传 allowDataLoss=true。", { address: rect.address, nonEmptyCells });
    }
    const topLeftBefore = nonEmptyCells.find((cell) => cell.row === rect.startRow && cell.column === rect.startColumn)?.value
      ?? values?.[0]?.[0] ?? null;
    try {
      range.merge(false);
      await context.sync();
    } catch (error) {
      throw excelBatchError("MERGE_FAILED", `Excel failed to merge ${rect.address}: ${formatOfficeError(error)}`, { address: rect.address });
    }
    let centered = false;
    if (input.center === true) {
      try {
        range.format.horizontalAlignment = "Center";
        range.format.load("horizontalAlignment");
      } catch (error) {
        warnings.push(`合并后居中失败：${formatOfficeError(error)}`);
      }
    }
    const mergedAfter = range.getMergedAreasOrNullObject();
    mergedAfter.load(["address", "areaCount"]);
    await context.sync();
    if (input.center === true) {
      try {
        centered = String(range.format.horizontalAlignment || "").toLowerCase() === "center";
      } catch (error) {
        warnings.push(`合并后居中回读失败：${formatOfficeError(error)}`);
      }
      if (!centered) warnings.push("已请求合并后居中，但回读 horizontalAlignment 未确认为 Center。");
    }
    const afterAreas = excelMergedAreasFromRangeAreas(mergedAfter, warnings);
    const observed = afterAreas.length === 1 && excelRectsEqual(afterAreas[0], rect);
    if (!observed) warnings.push("合并后的原生回读未确认请求区域为一个合并区域。");
    const verified = observed && (!input.center || centered);
    return {
      host: "Excel", sheetName, address: rect.address, indexBase: 1,
      merged: observed, changed: true, verified, centered,
      mergedCells: afterAreas, count: afterAreas.length, mergedCount: afterAreas.length,
      complete: true, truncated: false, readMethod: "getMergedAreasOrNullObject",
      topLeftBefore, discardedCells: nonEmptyCells.slice(1), warnings,
    };
  });
}
async function excelUnmergeCells(input = {}) {
  return Excel.run(async (context) => {
    const sheet = excelWorksheetForInput(context, input);
    const sheetName = input.sheetName || "";
    const warnings = [];
    const items = [];
    if (Array.isArray(input.mergedCells) && input.mergedCells.length) {
      for (const entry of input.mergedCells) {
        const address = typeof entry === "string" ? entry : entry?.address;
        if (address) items.push({ requestedAddress: String(address), asObject: true });
      }
    } else if (input.all === true) {
      const used = sheet.getUsedRange();
      used.load(["address"]);
      if (typeof used.getMergedAreasOrNullObject !== "function") {
        throw excelBatchError("HOST_UNSUPPORTED", "当前 Excel 版本不支持 getMergedAreasOrNullObject（需要 ExcelApi 1.13）。");
      }
      const merged = used.getMergedAreasOrNullObject();
      merged.load(["address", "areaCount"]);
      await context.sync();
      const areas = excelMergedAreasFromRangeAreas(merged, warnings);
      if (!areas.length) {
        return {
          host: "Excel", sheetName: sheetNameFromRangeAddress(used.address) || sheetName || "active",
          indexBase: 1, unmerged: false, changed: false, alreadyUnmerged: true, verified: true,
          unmergedCount: 0, unmergedCells: [], remainingMergedCells: [],
          complete: true, truncated: false, results: [], warnings,
        };
      }
      items.push({ requestedAddress: String(used.address || "").replace(/^.*!/, ""), all: true });
    } else if (input.address) {
      for (const address of splitExcelAreaAddressList(input.address)) items.push({ requestedAddress: address });
    } else {
      throw excelBatchError("INVALID_ARGUMENT", "excel.unmerge_cells 需要 address、mergedCells 或 all=true。");
    }
    const results = [];
    const unmergedCells = [];
    for (const item of items) {
      let beforeRange;
      try {
        beforeRange = sheet.getRange(item.requestedAddress);
        beforeRange.load(["address", "rowCount", "columnCount"]);
        if (typeof beforeRange.getMergedAreasOrNullObject !== "function") {
          results.push({ address: item.requestedAddress, ok: false, verified: false, error: "HOST_UNSUPPORTED", message: "当前 Excel 版本不支持 getMergedAreasOrNullObject（需要 ExcelApi 1.13）。" });
          continue;
        }
        const mergedBefore = beforeRange.getMergedAreasOrNullObject();
        mergedBefore.load(["address", "areaCount"]);
        await context.sync();
        const rect = parseExcelA1RangeRect(beforeRange.address || item.requestedAddress);
        if (!rect) {
          results.push({ address: item.requestedAddress, ok: false, verified: false, error: "INVALID_ARGUMENT", message: "无法解析地址。" });
          continue;
        }
        const areas = excelMergedAreasFromRangeAreas(mergedBefore, warnings);
        const partial = areas.filter((area) => !(
          area.startRow >= rect.startRow && area.endRow <= rect.endRow
          && area.startColumn >= rect.startColumn && area.endColumn <= rect.endColumn
        ));
        if (partial.length) {
          results.push({ address: rect.address, ok: false, verified: false, error: "UNMERGE_PARTIAL_REGION", message: "请求区域切穿了已有合并区域，请指定完整合并区域。", overlapping: partial });
          continue;
        }
        if (!areas.length) {
          results.push({ address: rect.address, ok: true, verified: true, alreadyUnmerged: true, changed: false, unmergedCells: [] });
          continue;
        }
        try {
          beforeRange.unmerge();
          await context.sync();
        } catch (error) {
          results.push({ address: rect.address, ok: false, verified: false, error: "UNMERGE_FAILED", message: formatOfficeError(error) });
          continue;
        }
        const mergedAfter = beforeRange.getMergedAreasOrNullObject();
        mergedAfter.load(["address", "areaCount"]);
        await context.sync();
        const remaining = excelMergedAreasFromRangeAreas(mergedAfter, warnings);
        const verified = remaining.length === 0;
        if (!verified) warnings.push(`取消合并后 ${rect.address} 仍读到 ${remaining.length} 个合并区域。`);
        results.push({
          address: rect.address, ok: true, verified, changed: true, alreadyUnmerged: false,
          unmergedCells: areas, remainingMergedCells: remaining,
          remainingMergedCount: remaining.length,
        });
        unmergedCells.push(...areas);
      } catch (error) {
        results.push({ address: item.requestedAddress, ok: false, verified: false, error: error.code || "UNMERGE_FAILED", message: formatOfficeError(error) });
      }
    }
    const unmergedCount = results.filter((item) => item.ok && !item.alreadyUnmerged).reduce((total, item) => total + (item.unmergedCells?.length || 0), 0);
    const allVerified = results.length > 0 && results.every((item) => item.verified === true);
    const remainingMergedCells = results.flatMap((item) => item.remainingMergedCells || []);
    return {
      host: "Excel", sheetName, indexBase: 1,
      unmerged: unmergedCount > 0, changed: unmergedCount > 0, verified: allVerified,
      unmergedCount, unmergedCells, remainingMergedCells, remainingMergedCount: remainingMergedCells.length,
      complete: true, truncated: false, results, warnings,
    };
  });
}

function loadTableForSummary(table, warnings = []) {
  try {
    table.load([
      "name",
      "style",
      "showHeaders",
      "showTotals",
      "showBandedRows",
      "showBandedColumns",
      "showFilterButton",
    ]);
  } catch (error) {
    warnings.push(`table.load: ${formatOfficeError(error)}`);
  }
  let range = null;
  try {
    range = table.getRange();
    range.load(["address", "rowCount", "columnCount"]);
  } catch (error) {
    warnings.push(`table.getRange: ${formatOfficeError(error)}`);
  }
  return range;
}

function tableSummary(table, range, sheetName, warnings = []) {
  const rangeAddress = safeReadProperty(range, "address", warnings, "table.range.address");
  const resolvedSheetName = sheetNameFromRangeAddress(rangeAddress) || sheetName || "";
  return {
    name: safeReadProperty(table, "name", warnings, "table.name"),
    sheetName: resolvedSheetName,
    range: rangeAddress,
    rowCount: safeReadProperty(range, "rowCount", warnings, "table.range.rowCount"),
    columnCount: safeReadProperty(range, "columnCount", warnings, "table.range.columnCount"),
    style: safeReadProperty(table, "style", warnings, "table.style"),
    showHeaders: safeReadProperty(table, "showHeaders", warnings, "table.showHeaders"),
    showTotals: safeReadProperty(table, "showTotals", warnings, "table.showTotals"),
    showBandedRows: safeReadProperty(table, "showBandedRows", warnings, "table.showBandedRows"),
    showBandedColumns: safeReadProperty(table, "showBandedColumns", warnings, "table.showBandedColumns"),
    showFilterButton: safeReadProperty(table, "showFilterButton", warnings, "table.showFilterButton"),
  };
}

async function excelListTables(input = {}) {
  return Excel.run(async (context) => {
    const warnings = [];
    const activeSheet = context.workbook.worksheets.getActiveWorksheet();
    activeSheet.load("name");
    const tableEntries = [];
    if (input.sheetName) {
      const sheet = context.workbook.worksheets.getItem(input.sheetName);
      sheet.load("name");
      const tables = sheet.tables;
      tables.load("items");
      await context.sync();
      for (const table of tables.items || []) {
        tableEntries.push({ table, range: loadTableForSummary(table, warnings), sheetName: sheet.name });
      }
      await context.sync();
    } else {
      const sheets = context.workbook.worksheets;
      sheets.load("items/name");
      await context.sync();
      for (const sheet of sheets.items || []) {
        try {
          sheet.tables.load("items");
        } catch (error) {
          warnings.push(`${sheet.name}.tables: ${formatOfficeError(error)}`);
        }
      }
      await context.sync();
      for (const sheet of sheets.items || []) {
        for (const table of sheet.tables.items || []) {
          tableEntries.push({ table, range: loadTableForSummary(table, warnings), sheetName: sheet.name });
        }
      }
      await context.sync();
    }
    return {
      host: "Excel",
      activeSheetName: activeSheet.name,
      tableCount: tableEntries.length,
      tables: tableEntries.map((entry) => tableSummary(entry.table, entry.range, entry.sheetName, warnings)),
      warnings,
    };
  });
}

async function findExcelTable(context, input, warnings = []) {
  const tableName = String(input.tableName || "").trim();
  if (!tableName) throw new Error("tableName is required.");
  if (input.sheetName) {
    const sheet = context.workbook.worksheets.getItem(input.sheetName);
    sheet.load("name");
    const table = sheet.tables.getItem(tableName);
    return { sheet, table };
  }
  const sheets = context.workbook.worksheets;
  sheets.load("items/name");
  await context.sync();
  for (const sheet of sheets.items || []) {
    try {
      const maybe = sheet.tables.getItemOrNullObject
        ? sheet.tables.getItemOrNullObject(tableName)
        : sheet.tables.getItem(tableName);
      maybe.load(["name"]);
      await context.sync();
      if (!maybe.isNullObject) return { sheet, table: maybe };
    } catch (error) {
      warnings.push(`${sheet.name}.${tableName}: ${formatOfficeError(error)}`);
    }
  }
  const error = new Error(`Table not found: ${tableName}`);
  error.code = "TABLE_NOT_FOUND";
  error.details = { tableName, sheetName: input.sheetName || "" };
  throw error;
}

async function excelAddTable(input) {
  return Excel.run(async (context) => {
    const warnings = [];
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    const table = sheet.tables.add(range, input.hasHeaders !== false);
    if (typeof input.tableName === "string" && input.tableName.trim()) table.name = input.tableName.trim();
    if (typeof input.style === "string" && input.style.trim()) table.style = input.style.trim();
    sheet.load("name");
    const tableRange = loadTableForSummary(table, warnings);
    await context.sync();
    return {
      host: "Excel",
      added: true,
      table: tableSummary(table, tableRange, sheet.name, warnings),
      warnings,
    };
  });
}

async function excelFormatTable(input) {
  return Excel.run(async (context) => {
    const warnings = [];
    const { sheet, table } = await findExcelTable(context, input, warnings);
    sheet.load("name");
    trySet(table, "style", input.style, warnings, "table.style");
    trySet(table, "showHeaders", input.showHeaders, warnings, "table.showHeaders");
    trySet(table, "showTotals", input.showTotals, warnings, "table.showTotals");
    trySet(table, "showBandedRows", input.showBandedRows, warnings, "table.showBandedRows");
    trySet(table, "showBandedColumns", input.showBandedColumns, warnings, "table.showBandedColumns");
    trySet(table, "showFilterButton", input.showFilterButton, warnings, "table.showFilterButton");
    const tableRange = loadTableForSummary(table, warnings);
    await context.sync();
    return {
      host: "Excel",
      formatted: true,
      table: tableSummary(table, tableRange, sheet.name, warnings),
      warnings,
      applied: Object.keys(input || {}).filter((key) => !["sessionId", "sheetName", "tableName"].includes(key)),
    };
  });
}

async function excelDeleteTable(input) {
  return Excel.run(async (context) => {
    const warnings = [];
    const { sheet, table } = await findExcelTable(context, input, warnings);
    sheet.load("name");
    const tableRange = loadTableForSummary(table, warnings);
    await context.sync();
    const before = tableSummary(table, tableRange, sheet.name, warnings);
    if (input.clearData === true) {
      if (tableRange) tableRange.clear(Excel.ClearApplyTo?.all || "All");
      if (typeof table.delete === "function") table.delete();
      else warnings.push("table.delete unavailable after clearing data");
    } else if (typeof table.convertToRange === "function") {
      table.convertToRange();
    } else if (typeof table.delete === "function") {
      table.delete();
      warnings.push("table.convertToRange unavailable; table object deleted through delete(), verify data was preserved by this Office host.");
    } else {
      throw new Error("Excel table delete/convert API is unavailable in this Office host.");
    }
    await context.sync();
    return {
      host: "Excel",
      deleted: true,
      tableName: input.tableName,
      sheetName: sheet.name,
      clearData: Boolean(input.clearData),
      preservedData: input.clearData !== true,
      before,
      warnings,
    };
  });
}

function normalizeEnumValue(value, fallback) {
  if (value === undefined || value === null || value === "") return fallback;
  return value;
}

async function excelAddComment(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address).getCell(0, 0);
    sheet.load("name");
    range.load("address");
    await context.sync();
    const targetAddress = range.address || `${sheet.name}!${input.address}`;
    if (!context.workbook.comments || typeof context.workbook.comments.add !== "function") {
      throw new Error("Excel comments API is unavailable in this Office host. Please update Office or use a newer Excel API requirement set.");
    }
    context.workbook.comments.add(targetAddress, input.text || "");
    await context.sync();
    return {
      host: "Excel",
      sheetName: sheet.name,
      address: targetAddress,
      commented: true,
    };
  });
}

async function excelAddImage(input) {
  return Excel.run(async (context) => {
    const warnings = [];
    const unsupported = [];
    const applied = [];
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    if (!sheet.shapes || typeof sheet.shapes.addImage !== "function") {
      return {
        host: "Excel",
        inserted: false,
        unsupported: ["shapes.addImage"],
        warnings: ["Excel image shapes are unavailable in this Office host."],
      };
    }
    const imageBase64 = imageBase64FromInput(input);
    const shape = sheet.shapes.addImage(imageBase64);
    if (typeof input.name === "string" && input.name.trim()) {
      shape.name = input.name.trim();
      applied.push("name");
    }
    if (input.address) {
      try {
        const anchor = sheet.getRange(input.address).getCell(0, 0);
        anchor.load(["left", "top", "address"]);
        await context.sync();
        shape.left = anchor.left;
        shape.top = anchor.top;
        applied.push("address");
      } catch (error) {
        warnings.push(`address anchor: ${formatOfficeError(error)}`);
      }
    }
    applyImageShapeProperties(shape, input, applied, unsupported, warnings);
    if (input.selectInserted && typeof shape.select === "function") {
      try {
        shape.select();
        applied.push("select");
      } catch (error) {
        warnings.push(`select: ${formatOfficeError(error)}`);
      }
    }
    shape.load(["name", "left", "top", "width", "height"]);
    await context.sync();
    return {
      host: "Excel",
      inserted: true,
      image: true,
      sheetName: sheet.name,
      name: shape.name,
      left: safeReadProperty(shape, "left", warnings, "shape.left"),
      top: safeReadProperty(shape, "top", warnings, "shape.top"),
      width: safeReadProperty(shape, "width", warnings, "shape.width"),
      height: safeReadProperty(shape, "height", warnings, "shape.height"),
      selected: Boolean(input.selectInserted),
      applied,
      unsupported,
      warnings,
    };
  });
}

async function excelFormatImage(input) {
  return Excel.run(async (context) => {
    const warnings = [];
    const unsupported = [];
    const applied = [];
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    if (!sheet.shapes) {
      return {
        host: "Excel",
        formatted: false,
        unsupported: ["shapes"],
        warnings: ["Excel shapes are unavailable in this Office host."],
      };
    }
    const name = String(input.name || "").trim();
    if (!name) {
      const error = new Error("name is required to format an Excel image.");
      error.code = "IMAGE_NAME_REQUIRED";
      throw error;
    }
    const shape = sheet.shapes.getItem(name);
    applyImageShapeProperties(shape, input, applied, unsupported, warnings);
    if (typeof input.newName === "string" && input.newName.trim()) {
      shape.name = input.newName.trim();
      applied.push("newName");
    }
    if (input.select && typeof shape.select === "function") {
      try {
        shape.select();
        applied.push("select");
      } catch (error) {
        warnings.push(`select: ${formatOfficeError(error)}`);
      }
    }
    shape.load(["name", "left", "top", "width", "height"]);
    await context.sync();
    return {
      host: "Excel",
      formatted: true,
      image: true,
      sheetName: sheet.name,
      name: shape.name,
      left: safeReadProperty(shape, "left", warnings, "shape.left"),
      top: safeReadProperty(shape, "top", warnings, "shape.top"),
      width: safeReadProperty(shape, "width", warnings, "shape.width"),
      height: safeReadProperty(shape, "height", warnings, "shape.height"),
      selected: Boolean(input.select),
      applied,
      unsupported,
      warnings,
    };
  });
}

async function excelDeleteImage(input) {
  return Excel.run(async (context) => {
    const warnings = [];
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    if (!sheet.shapes) {
      return {
        host: "Excel",
        deleted: false,
        unsupported: ["shapes"],
        warnings: ["Excel shapes are unavailable in this Office host."],
      };
    }
    const name = String(input.name || "").trim();
    if (!name) {
      const error = new Error("name is required to delete an Excel image.");
      error.code = "IMAGE_NAME_REQUIRED";
      throw error;
    }
    const shape = sheet.shapes.getItem(name);
    shape.load(["name", "left", "top", "width", "height"]);
    await context.sync();
    const before = {
      name: shape.name,
      left: safeReadProperty(shape, "left", warnings, "shape.left"),
      top: safeReadProperty(shape, "top", warnings, "shape.top"),
      width: safeReadProperty(shape, "width", warnings, "shape.width"),
      height: safeReadProperty(shape, "height", warnings, "shape.height"),
    };
    if (typeof shape.delete !== "function") {
      return {
        host: "Excel",
        deleted: false,
        sheetName: sheet.name,
        name,
        before,
        unsupported: ["shape.delete"],
        warnings: ["Excel shape.delete is unavailable in this Office host."],
      };
    }
    shape.delete();
    await context.sync();
    return {
      host: "Excel",
      deleted: true,
      image: true,
      sheetName: sheet.name,
      name,
      before,
      warnings,
    };
  });
}

async function excelClearRange(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    const applyTo = normalizeEnumValue(input.applyTo, Excel.ClearApplyTo?.all || "All");
    range.clear(applyTo);
    range.load(["address", "rowCount", "columnCount"]);
    await context.sync();
    return {
      host: "Excel",
      sheetName: input.sheetName || "active",
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      cleared: true,
      applyTo,
    };
  });
}

async function excelInsertRange(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    const shift = input.shift === "Right"
      ? Excel.InsertShiftDirection?.right || "Right"
      : Excel.InsertShiftDirection?.down || "Down";
    const inserted = range.insert(shift);
    inserted.load(["address", "rowCount", "columnCount"]);
    await context.sync();
    return {
      host: "Excel",
      sheetName: input.sheetName || "active",
      address: inserted.address,
      rowCount: inserted.rowCount,
      columnCount: inserted.columnCount,
      inserted: true,
      shift: input.shift,
    };
  });
}

async function excelDeleteRange(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    const shift = input.shift === "Left"
      ? Excel.DeleteShiftDirection?.left || "Left"
      : Excel.DeleteShiftDirection?.up || "Up";
    range.delete(shift);
    await context.sync();
    return {
      host: "Excel",
      sheetName: input.sheetName || "active",
      address: input.address,
      deleted: true,
      shift: input.shift,
    };
  });
}

async function excelSetDataValidation(input) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    if (!range.dataValidation) {
      throw new Error("Excel data validation API is unavailable in this Office host. Please update Office or use a newer Excel API requirement set.");
    }
    if (input.clear) {
      range.dataValidation.clear();
    } else {
      if (input.rule) range.dataValidation.rule = input.rule;
      if (input.prompt) range.dataValidation.prompt = input.prompt;
      if (input.errorAlert) range.dataValidation.errorAlert = input.errorAlert;
      if (typeof input.ignoreBlanks === "boolean") range.dataValidation.ignoreBlanks = input.ignoreBlanks;
    }
    sheet.load("name");
    range.load(["address", "rowCount", "columnCount"]);
    await context.sync();
    rememberExcelDataValidation(sheet.name, range.address, input);
    return {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      dataValidationSet: !input.clear,
      dataValidationCleared: Boolean(input.clear),
      validation: input.clear
        ? null
        : {
            rule: clonePlain(input.rule),
            prompt: clonePlain(input.prompt),
            errorAlert: clonePlain(input.errorAlert),
            ignoreBlanks: input.ignoreBlanks,
            source: "input",
          },
    };
  });
}

async function excelGetDataValidation(input) {
  return Excel.run(async (context) => {
    const warnings = [];
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    if (!range.dataValidation) {
      return {
        host: "Excel",
        sheetName: input.sheetName || "active",
        address: input.address,
        validation: null,
        warnings: ["Excel data validation API is unavailable in this Office host."],
      };
    }
    sheet.load("name");
    range.load(["address", "rowCount", "columnCount"]);
    try {
      range.dataValidation.load("rule,prompt,errorAlert,ignoreBlanks,valid");
    } catch (error) {
      warnings.push(`dataValidation.load: ${formatOfficeError(error)}`);
    }
    await context.sync();
    const hostValidation = {
      rule: safeReadProperty(range.dataValidation, "rule", warnings, "dataValidation.rule"),
      prompt: safeReadProperty(range.dataValidation, "prompt", warnings, "dataValidation.prompt"),
      errorAlert: safeReadProperty(range.dataValidation, "errorAlert", warnings, "dataValidation.errorAlert"),
      ignoreBlanks: safeReadProperty(range.dataValidation, "ignoreBlanks", warnings, "dataValidation.ignoreBlanks"),
      valid: safeReadProperty(range.dataValidation, "valid", warnings, "dataValidation.valid"),
    };
    let jsonValidation = null;
    try {
      if (typeof range.dataValidation.toJSON === "function") {
        jsonValidation = range.dataValidation.toJSON();
      }
    } catch (error) {
      warnings.push(`dataValidation.toJSON: ${formatOfficeError(error)}`);
    }
    const cachedValidation = getRememberedExcelDataValidation(sheet.name, range.address)
      || getRememberedExcelDataValidation(sheet.name, input.address);
    const hasHostRule = hostValidation.rule && Object.keys(hostValidation.rule || {}).length > 0;
    const validation = {
      ...hostValidation,
      ...(jsonValidation || {}),
    };
    if (!hasHostRule && cachedValidation?.rule) {
      validation.rule = clonePlain(cachedValidation.rule);
      validation.prompt = validation.prompt || clonePlain(cachedValidation.prompt);
      validation.errorAlert = validation.errorAlert || clonePlain(cachedValidation.errorAlert);
      if (validation.ignoreBlanks === undefined) validation.ignoreBlanks = cachedValidation.ignoreBlanks;
      validation.cached = true;
      validation.cacheSource = cachedValidation.source;
      warnings.push("dataValidation.rule was not returned by Office.js; using the last rule set by Connector Suite DSH for this range.");
    }
    return {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      validation,
      warnings,
    };
  });
}

function addressMatchesSheet(address, sheetName) {
  if (!sheetName) return true;
  const prefix = String(address || "").split("!")[0].replace(/^'|'$/g, "");
  return prefix === sheetName;
}

function rangeContainsAddress(rangeAddress, cellAddress) {
  if (!rangeAddress) return true;
  const parsed = parseWorksheetAddress(rangeAddress);
  const localRange = String(rangeAddress).split("!").pop().replace(/\$/g, "");
  const [startRaw, endRaw = startRaw] = localRange.split(":");
  const start = parseWorksheetAddress(startRaw);
  const end = parseWorksheetAddress(endRaw);
  const cell = parseWorksheetAddress(String(cellAddress).split("!").pop());
  const minRow = Math.min(start.startRowIndex, end.startRowIndex);
  const maxRow = Math.max(start.startRowIndex, end.startRowIndex);
  const minCol = Math.min(start.startColumnIndex, end.startColumnIndex);
  const maxCol = Math.max(start.startColumnIndex, end.startColumnIndex);
  return cell.startRowIndex >= minRow && cell.startRowIndex <= maxRow && cell.startColumnIndex >= minCol && cell.startColumnIndex <= maxCol;
}

async function excelListComments(input = {}) {
  return Excel.run(async (context) => {
    const warnings = [];
    if (!context.workbook.comments || typeof context.workbook.comments.load !== "function") {
      return { host: "Excel", count: 0, comments: [], warnings: ["Excel comments API is unavailable in this Office host."] };
    }
    const comments = context.workbook.comments;
    comments.load("items");
    await context.sync();
    const items = comments.items || [];
    const locations = new Map();
    for (const comment of items) {
      try {
        comment.load(["content", "authorName", "creationDate"]);
      } catch (error) {
        warnings.push(`comment.load: ${formatOfficeError(error)}`);
      }
      try {
        const location = typeof comment.getLocation === "function" ? comment.getLocation() : null;
        if (location) {
          locations.set(comment, location);
          location.load(["address"]);
        }
      } catch (error) {
        warnings.push(`comment.getLocation: ${formatOfficeError(error)}`);
      }
    }
    await context.sync();
    const commentsOut = [];
    for (let index = 0; index < items.length; index += 1) {
      const comment = items[index];
      const location = locations.get(comment);
      const address = safeReadProperty(location, "address", warnings, `comment ${index}.address`) || "";
      if (!addressMatchesSheet(address, input.sheetName)) continue;
      if (input.address && !rangeContainsAddress(input.address, address)) continue;
      commentsOut.push({
        index,
        address,
        text: safeReadProperty(comment, "content", warnings, `comment ${index}.content`),
        author: safeReadProperty(comment, "authorName", warnings, `comment ${index}.authorName`),
        creationDate: safeReadProperty(comment, "creationDate", warnings, `comment ${index}.creationDate`),
      });
    }
    return {
      host: "Excel",
      sheetName: input.sheetName || "",
      count: commentsOut.length,
      comments: commentsOut,
      warnings,
    };
  });
}

async function excelReadUsedRange(input = {}) {
  return Excel.run(async (context) => {
    const warnings = [];
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getUsedRangeOrNullObject
      ? sheet.getUsedRangeOrNullObject()
      : sheet.getUsedRange();
    sheet.load("name");
    range.load(["address", "values", "text", "rowCount", "columnCount"]);
    if (input.includeFormulas) range.load("formulas");
    const loadedBorders = input.includeFormats ? loadRangeFormats(range, warnings) : {};
    await context.sync();
    if (range.isNullObject) {
      return { host: "Excel", sheetName: sheet.name, address: "", rowCount: 0, columnCount: 0, values: [], text: [], formulas: [], warnings };
    }
    const output = {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      values: range.values,
      text: range.text,
    };
    if (input.includeFormulas) output.formulas = range.formulas;
    if (input.includeFormats) {
      output.formats = readRangeFormats(range, loadedBorders, warnings);
      output.format = output.formats;
    }
    if (warnings.length) output.formatWarnings = warnings;
    return output;
  });
}

function matchCellText(cell, query, options = {}) {
  const haystack = String(cell ?? "");
  const needle = String(query ?? "");
  const source = options.matchCase ? haystack : haystack.toLowerCase();
  const target = options.matchCase ? needle : needle.toLowerCase();
  return options.matchEntireCell ? source === target : source.includes(target);
}

async function excelFindCells(input) {
  return Excel.run(async (context) => {
    const query = String(input.query || "");
    if (!query) throw new Error("query is required.");
    const sheet = input.sheetName
      ? context.workbook.worksheets.getItem(input.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getUsedRangeOrNullObject
      ? sheet.getUsedRangeOrNullObject()
      : sheet.getUsedRange();
    sheet.load("name");
    range.load(["address", "values", "formulas", "text", "rowCount", "columnCount"]);
    await context.sync();
    if (range.isNullObject) {
      return { host: "Excel", sheetName: sheet.name, query, matchedCount: 0, matches: [], warnings: ["Worksheet used range is empty."] };
    }
    const searchIn = input.searchIn || "values";
    const sourceMatrix = searchIn === "formulas" ? range.formulas : searchIn === "text" ? range.text : range.values;
    const origin = parseWorksheetAddress(range.address);
    const maxResults = Math.max(1, Math.floor(input.maxResults || 100));
    const matches = [];
    for (let rowIndex = 0; rowIndex < range.rowCount; rowIndex += 1) {
      for (let columnIndex = 0; columnIndex < range.columnCount; columnIndex += 1) {
        const candidate = sourceMatrix?.[rowIndex]?.[columnIndex];
        if (!matchCellText(candidate, query, input)) continue;
        const absoluteRow = origin.startRowIndex + rowIndex;
        const absoluteColumn = origin.startColumnIndex + columnIndex;
        const localAddress = cellAddressFromIndexes(absoluteRow, absoluteColumn);
        matches.push({
          address: `${sheet.name}!${localAddress}`,
          value: range.values?.[rowIndex]?.[columnIndex],
          formula: range.formulas?.[rowIndex]?.[columnIndex],
          text: range.text?.[rowIndex]?.[columnIndex],
          rowIndex: absoluteRow,
          columnIndex: absoluteColumn,
        });
      }
    }
    return {
      host: "Excel",
      sheetName: sheet.name,
      query,
      searchIn,
      matchedCount: matches.length,
      matches: matches.slice(0, maxResults),
      truncated: matches.length > maxResults,
      usedRangeAddress: range.address,
    };
  });
}

function applyExcelFormatToRange(range, sheet, input = {}) {
  if (input.fillColor) range.format.fill.color = input.fillColor;
  if (input.fontColor) range.format.font.color = input.fontColor;
  if (input.fontName) range.format.font.name = input.fontName;
  if (typeof input.fontSize === "number") range.format.font.size = input.fontSize;
  if (typeof input.bold === "boolean") range.format.font.bold = input.bold;
  if (input.horizontalAlignment) range.format.horizontalAlignment = input.horizontalAlignment;
  if (input.verticalAlignment) range.format.verticalAlignment = input.verticalAlignment;
  if (typeof input.wrapText === "boolean") range.format.wrapText = input.wrapText;
  if (typeof input.rowHeight === "number") range.format.rowHeight = input.rowHeight;
  const columnWidthInfo = resolveColumnWidth(input);
  if (columnWidthInfo) range.format.columnWidth = columnWidthInfo.appliedColumnWidth;
  if (input.numberFormat) range.numberFormat = input.numberFormat;
  if (input.merge === true) range.merge(false);
  if (input.merge === false || input.unmerge === true) range.unmerge();
  if (input.borderStyle || input.borderColor) {
    const borderIds = [
      Excel.BorderIndex.edgeTop,
      Excel.BorderIndex.edgeBottom,
      Excel.BorderIndex.edgeLeft,
      Excel.BorderIndex.edgeRight,
      Excel.BorderIndex.insideHorizontal,
      Excel.BorderIndex.insideVertical,
    ];
    for (const borderId of borderIds) {
      const border = range.format.borders.getItem(borderId);
      if (input.borderStyle) border.style = input.borderStyle;
      if (input.borderColor) border.color = input.borderColor;
    }
  }
  if (input.autofitColumns) range.format.autofitColumns();
  if (input.autofitRows) range.format.autofitRows();
  if (input.autoFilter) sheet.autoFilter.apply(range);
  if (Object.prototype.hasOwnProperty.call(input, "freezePanes")) {
    if (input.freezePanes === true) sheet.freezePanes.freezeAt(range);
    else if (input.freezePanes === "none" || input.freezePanes === false) sheet.freezePanes.unfreeze();
  }
}

async function excelGetColumnWidths(input = {}) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName ? context.workbook.worksheets.getItem(input.sheetName) : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    range.load(["address", "rowCount", "columnCount"]);
    sheet.load("name");
    await context.sync();
    const bounds = parseExcelRangeBounds(range.address, range.rowCount, range.columnCount);
    const columns = [];
    for (let offset = 0; offset < range.columnCount; offset += 1) {
      const absoluteColumn = bounds.startColumnIndex + offset;
      const columnName = columnNameFromIndex(absoluteColumn);
      const columnRange = sheet.getRange(`${columnName}:${columnName}`);
      columnRange.format.load(["columnWidth"]);
      try { columnRange.load(["columnHidden"]); } catch { /* host dependent */ }
      columns.push({ columnName, columnRange });
    }
    await context.sync();
    return {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      columns: columns.map(({ columnName, columnRange }) => ({
        column: columnName,
        width: columnRange.format.columnWidth,
        excelUiWidth: officeJsColumnWidthToExcelUi(columnRange.format.columnWidth),
        hidden: Boolean(columnRange.columnHidden),
        address: `${sheet.name}!${columnName}:${columnName}`,
      })),
    };
  });
}

async function excelAutofitColumns(input = {}) {
  return Excel.run(async (context) => {
    const sheet = input.sheetName ? context.workbook.worksheets.getItem(input.sheetName) : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(input.address);
    range.load(["address", "rowCount", "columnCount", "values", "text"]);
    sheet.load("name");
    await context.sync();
    range.format.autofitColumns();
    await context.sync();
    const mode = input.mode || "report";
    const sampleRows = Math.max(1, Math.floor(input.sampleRows || 200));
    const bounds = parseExcelRangeBounds(range.address, range.rowCount, range.columnCount);
    const roleMap = buildColumnRoleMap(input, bounds);
    const summaries = [];
    for (let offset = 0; offset < range.columnCount; offset += 1) {
      const absoluteColumn = bounds.startColumnIndex + offset;
      const column = columnNameFromIndex(absoluteColumn);
      const values = columnValues(range.text || range.values || [], offset, sampleRows);
      const sampledMaxTextLength = values.reduce((max, value) => Math.max(max, textVisualLength(value)), 0);
      const detectedRole = detectColumnRole(column, values, roleMap.get(column));
      const widthRules = widthBoundsForRole(detectedRole, mode, input);
      const recommendedWidth = recommendedWidthForColumn(detectedRole, sampledMaxTextLength, mode, input);
      const columnRange = sheet.getRange(`${column}:${column}`);
      const appliedOfficeWidth = excelUiColumnWidthToOfficeJs(recommendedWidth);
      columnRange.format.columnWidth = appliedOfficeWidth;
      if (detectedRole === "remark" || detectedRole === "project" || detectedRole === "text") columnRange.format.wrapText = true;
      summaries.push({
        column,
        detectedRole,
        sampledMaxTextLength,
        minWidth: widthRules.minWidth,
        maxWidth: widthRules.maxWidth,
        appliedWidth: recommendedWidth,
        appliedOfficeJsWidth: appliedOfficeWidth,
        warnings: [],
      });
    }
    await context.sync();
    range.load(["text"]);
    await context.sync();
    return {
      host: "Excel",
      sheetName: sheet.name,
      address: range.address,
      mode,
      formatted: true,
      hasHashes: textMatrixHasHashes(range.text || []),
      columns: summaries,
      warnings: textMatrixHasHashes(range.text || []) ? ["Display text still contains ### after autofit; consider increasing maxColumnWidth for amount columns."] : [],
    };
  });
}

function normalizeReportPresetInput(input = {}) {
  return {
    ...input,
    rangeAddress: input.range || input.address,
    style: input.style || "formal",
    tableType: input.tableType || "generic_report_table",
  };
}

async function excelApplyReportTablePreset(input = {}) {
  return Excel.run(async (context) => {
    const options = normalizeReportPresetInput(input);
    if (!options.rangeAddress) throw new Error("range is required.");
    const sheet = options.sheetName ? context.workbook.worksheets.getItem(options.sheetName) : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(options.rangeAddress);
    range.load(["address", "rowCount", "columnCount", "values", "text"]);
    sheet.load("name");
    await context.sync();

    const bounds = parseExcelRangeBounds(range.address, range.rowCount, range.columnCount);
    const startRow = bounds.startRowIndex + 1;
    const endRow = bounds.endRowIndex + 1;
    const startCol = columnNameFromIndex(bounds.startColumnIndex);
    const endCol = columnNameFromIndex(bounds.endColumnIndex);
    const headerRow = Number(options.headerRow || startRow + 1);
    const titleRow = Number(options.titleRow || startRow);
    const totalRow = Number(options.totalRow || endRow);
    const bodyStartRow = headerRow + 1;
    const bodyEndRow = Math.max(bodyStartRow, totalRow - 1);
    const warnings = [];

    range.format.font.name = "宋体";
    range.format.font.size = options.style === "compact" ? 9 : 10.5;
    range.format.verticalAlignment = Excel.VerticalAlignment.center;
    applyExcelBorder(range, Excel.BorderLineStyle.continuous, "#808080");

    const titleRange = sheet.getRange(`${startCol}${titleRow}:${endCol}${titleRow}`);
    titleRange.merge(false);
    titleRange.format.font.name = "宋体";
    titleRange.format.font.size = options.style === "compact" ? 12 : 14;
    titleRange.format.font.bold = true;
    titleRange.format.horizontalAlignment = Excel.HorizontalAlignment.center;
    titleRange.format.verticalAlignment = Excel.VerticalAlignment.center;
    titleRange.format.rowHeight = 24;

    const headerRange = sheet.getRange(`${startCol}${headerRow}:${endCol}${headerRow}`);
    headerRange.format.fill.color = "#D9EAF7";
    headerRange.format.font.bold = true;
    headerRange.format.horizontalAlignment = Excel.HorizontalAlignment.center;
    headerRange.format.verticalAlignment = Excel.VerticalAlignment.center;
    headerRange.format.wrapText = true;
    headerRange.format.rowHeight = 30;

    if (bodyStartRow <= endRow) {
      const bodyRange = sheet.getRange(`${startCol}${bodyStartRow}:${endCol}${endRow}`);
      bodyRange.format.verticalAlignment = Excel.VerticalAlignment.center;
    }

    const totalRange = sheet.getRange(`${startCol}${totalRow}:${endCol}${totalRow}`);
    totalRange.format.font.bold = true;
    totalRange.format.fill.color = "#EAF2F8";

    const roleMap = buildColumnRoleMap(options, bounds);
    const columnSummaries = [];
    for (let offset = 0; offset < range.columnCount; offset += 1) {
      const absoluteColumn = bounds.startColumnIndex + offset;
      const column = columnNameFromIndex(absoluteColumn);
      const values = columnValues(range.text || range.values || [], offset, Number(options.sampleRows || 200));
      const role = detectColumnRole(column, values, roleMap.get(column));
      const columnRange = sheet.getRange(`${column}${bodyStartRow}:${column}${endRow}`);
      if (role === "amount") {
        columnRange.format.horizontalAlignment = Excel.HorizontalAlignment.right;
        columnRange.numberFormat = [["#,##0.00;[Red](#,##0.00);–"]];
      } else if (role === "percent") {
        columnRange.format.horizontalAlignment = Excel.HorizontalAlignment.center;
        columnRange.numberFormat = [["0.00%"]];
      } else {
        columnRange.format.horizontalAlignment = Excel.HorizontalAlignment.left;
      }
      if (["remark", "project", "text"].includes(role)) columnRange.format.wrapText = true;
      columnSummaries.push({ column, detectedRole: role, sampledMaxTextLength: values.reduce((max, value) => Math.max(max, textVisualLength(value)), 0) });
    }

    range.format.autofitColumns();
    await context.sync();

    const widthResult = [];
    for (const summary of columnSummaries) {
      const width = recommendedWidthForColumn(summary.detectedRole, summary.sampledMaxTextLength, options.style === "compact" ? "compact" : "report", options);
      const columnRange = sheet.getRange(`${summary.column}:${summary.column}`);
      columnRange.format.columnWidth = excelUiColumnWidthToOfficeJs(width);
      widthResult.push({ ...summary, appliedWidth: width, appliedOfficeJsWidth: excelUiColumnWidthToOfficeJs(width) });
    }
    range.format.autofitRows();
    await context.sync();
    range.load(["text"]);
    await context.sync();
    const hasHashes = textMatrixHasHashes(range.text || []);
    if (hasHashes) warnings.push("Display text contains ### after report preset; increase maxColumnWidth for amount columns or inspect merged cells.");
    return {
      host: "Excel",
      sheetName: sheet.name,
      presetApplied: true,
      tableType: options.tableType,
      style: options.style,
      usedRange: range.address,
      hasHashes,
      columnsAdjusted: widthResult,
      warnings,
      recommendedManualChecks: [
        "检查打印分页和页边距是否符合报告模板。",
        "检查金额列是否需要隐藏小数或按万元单位展示。",
        "检查长备注是否需要人工换行以适配 Word 粘贴。",
      ],
    };
  });
}

function scheduleExcelVerifyRanges(context, verifyRanges = []) {
  const entries = [];
  for (const item of verifyRanges) {
    if (!item?.address) continue;
    const sheet = item.sheetName
      ? context.workbook.worksheets.getItem(item.sheetName)
      : context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(item.address);
    const includeValues = item.includeValues !== false;
    const includeFormulas = item.includeFormulas !== false;
    const fields = ["address", "rowCount", "columnCount"];
    if (includeValues) fields.push("values");
    if (includeFormulas) fields.push("formulas");
    if (item.includeText === true) fields.push("text");
    if (item.includeNumberFormats === true) fields.push("numberFormat");
    range.load(fields);
    sheet.load("name");
    const formatWarnings = [];
    const loadedBorders = item.includeFormats === true ? loadRangeFormats(range, formatWarnings) : {};
    entries.push({ item, sheet, range, includeValues, includeFormulas, formatWarnings, loadedBorders });
  }
  return entries;
}

function collectExcelVerifyRanges(entries) {
  return entries.map(({ item, sheet, range, includeValues, includeFormulas, formatWarnings, loadedBorders }) => {
    const output = {
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
    };
    if (includeValues) output.values = range.values;
    if (includeFormulas) output.formulas = range.formulas;
    if (item.includeText === true) output.text = range.text;
    if (item.includeNumberFormats === true) output.numberFormats = range.numberFormat;
    if (item.includeFormats === true) {
      output.formats = readRangeFormats(range, loadedBorders, formatWarnings);
      if (formatWarnings.length) output.formatWarnings = formatWarnings;
    }
    return output;
  });
}

async function verifyExcelWriteRanges(context, verifyRanges = []) {
  const entries = scheduleExcelVerifyRanges(context, verifyRanges);
  await context.sync();
  return collectExcelVerifyRanges(entries);
}

// ---------------------------------------------------------------------------
// Excel 严格批量写入（verifyAfterBatch=true）
// 顺序：本地参数校验 → 一次性只读预检 → 冻结计划 → 一次性排队写入 → 断言级回读验证
// 铁律：预检失败零写入；验证必须由计划生成必验集；无法验证的字段标 unsupported，不得冒充 passed。
// ---------------------------------------------------------------------------

const EXCEL_BATCH_DIFF_LIMIT = 20;
const EXCEL_BATCH_BORDER_EDGES = [
  ["edgeTop", "top"],
  ["edgeBottom", "bottom"],
  ["edgeLeft", "left"],
  ["edgeRight", "right"],
  ["insideHorizontal", "insideHorizontal"],
  ["insideVertical", "insideVertical"],
];
const EXCEL_BATCH_VERIFIABLE_FORMAT_FIELDS = [
  ["fillColor", "format.fillColor"],
  ["fontColor", "format.fontColor"],
  ["fontName", "format.fontName"],
  ["fontSize", "format.fontSize"],
  ["bold", "format.bold"],
  ["horizontalAlignment", "format.horizontalAlignment"],
  ["verticalAlignment", "format.verticalAlignment"],
  ["wrapText", "format.wrapText"],
  ["rowHeight", "format.rowHeight"],
];

function excelBatchError(code, message, details = null) {
  const error = new Error(message);
  error.code = code;
  if (details) error.details = details;
  return error;
}

function isExcelSheetNotFoundError(error) {
  const code = String(error?.code || "");
  const message = String(error?.message || "");
  return code === "ItemNotFound" || /ItemNotFound/i.test(message);
}

function isBlankExcelCellValue(value) {
  return value === null || value === undefined || value === "";
}

function excelNumbersEqual(expected, actual) {
  if (!Number.isFinite(expected) || !Number.isFinite(actual)) return Object.is(expected, actual);
  const scale = Math.max(Math.abs(expected), Math.abs(actual), 1);
  return Math.abs(expected - actual) <= scale * 1e-12;
}

function excelCellValuesEqual(expected, actual) {
  if (isBlankExcelCellValue(expected) && isBlankExcelCellValue(actual)) return true;
  if (typeof expected === "number" && typeof actual === "number") return excelNumbersEqual(expected, actual);
  if (typeof expected === "boolean" || typeof actual === "boolean") return expected === actual;
  if (typeof expected === "number" || typeof actual === "number") return false;
  if (expected instanceof Date || actual instanceof Date) {
    const left = expected instanceof Date ? expected.getTime() : Date.parse(String(expected));
    const right = actual instanceof Date ? actual.getTime() : Date.parse(String(actual));
    return Number.isFinite(left) && Number.isFinite(right) ? left === right : false;
  }
  return String(expected) === String(actual);
}

// 只在双引号字符串字面量之外去空白并小写，字面量内容保持原样。
function normalizeExcelFormulaForCompare(value) {
  const text = String(value ?? "");
  let out = "";
  let inString = false;
  for (let index = 0; index < text.length; index += 1) {
    const char = text[index];
    if (inString) {
      out += char;
      if (char === '"') {
        if (text[index + 1] === '"') {
          out += '"';
          index += 1;
        } else {
          inString = false;
        }
      }
      continue;
    }
    if (char === '"') {
      inString = true;
      out += char;
      continue;
    }
    if (/\s/.test(char)) continue;
    out += char.toLowerCase();
  }
  return out;
}

function excelFormulaStringsEqual(expected, actual) {
  return normalizeExcelFormulaForCompare(expected) === normalizeExcelFormulaForCompare(actual);
}

function normalizeExcelColorForCompare(value) {
  const text = String(value ?? "").trim().toUpperCase();
  if (!text) return "";
  const hex = text.startsWith("#") ? text.slice(1) : text;
  if (/^[0-9A-F]{8}$/.test(hex)) return `#${hex.slice(2)}`;
  if (/^[0-9A-F]{6}$/.test(hex)) return `#${hex}`;
  return text;
}

function excelFormatValuesEqual(field, expected, actual) {
  if (actual === undefined || actual === null) return false;
  switch (field) {
    case "fillColor":
    case "fontColor":
    case "borderColor":
      return normalizeExcelColorForCompare(expected) === normalizeExcelColorForCompare(actual);
    case "fontSize":
    case "rowHeight":
    case "columnWidth":
      return typeof actual === "number" ? Math.abs(actual - Number(expected)) <= 0.01 : String(expected) === String(actual);
    case "bold":
    case "wrapText":
      return expected === actual;
    case "fontName":
    case "horizontalAlignment":
    case "verticalAlignment":
    case "borderStyle":
      return String(expected).trim().toLowerCase() === String(actual).trim().toLowerCase();
    default:
      return String(expected) === String(actual);
  }
}

function excelBoundsFromRange(range) {
  const parsed = parseExcelRangeBounds(range.address, range.rowCount, range.columnCount);
  return {
    startRowIndex: parsed.startRowIndex,
    startColumnIndex: parsed.startColumnIndex,
    rowCount: parsed.endRowIndex - parsed.startRowIndex + 1,
    columnCount: parsed.endColumnIndex - parsed.startColumnIndex + 1,
  };
}

function excelBoundsLocalAddress(bounds) {
  const start = cellAddressFromIndexes(bounds.startRowIndex, bounds.startColumnIndex);
  if (bounds.rowCount === 1 && bounds.columnCount === 1) return start;
  const end = cellAddressFromIndexes(bounds.startRowIndex + bounds.rowCount - 1, bounds.startColumnIndex + bounds.columnCount - 1);
  return `${start}:${end}`;
}

function excelBoundsIntersect(left, right) {
  return !(left.startRowIndex + left.rowCount - 1 < right.startRowIndex
    || right.startRowIndex + right.rowCount - 1 < left.startRowIndex
    || left.startColumnIndex + left.columnCount - 1 < right.startColumnIndex
    || right.startColumnIndex + right.columnCount - 1 < left.startColumnIndex);
}

function assertExcelMatrixShape(label, matrix) {
  if (matrix === undefined || matrix === null) return;
  if (!Array.isArray(matrix)) throw excelBatchError("INVALID_ARGUMENT", `${label} 必须是二维数组。`);
  const width = Array.isArray(matrix[0]) ? matrix[0].length : -1;
  matrix.forEach((row, rowIndex) => {
    if (!Array.isArray(row)) throw excelBatchError("INVALID_ARGUMENT", `${label} 第 ${rowIndex + 1} 行不是数组。`);
    if (row.length !== width) throw excelBatchError("INVALID_ARGUMENT", `${label} 每行列数必须一致（第 ${rowIndex + 1} 行为 ${row.length}，期望 ${width}）。`);
  });
}

function assertExcelFormulaMatrix(label, matrix) {
  assertExcelMatrixShape(label, matrix);
  if (!Array.isArray(matrix)) return;
  matrix.forEach((row, rowIndex) => {
    row.forEach((cell, columnIndex) => {
      if (cell === null || cell === undefined || cell === "") return;
      if (typeof cell !== "string") {
        throw excelBatchError("INVALID_ARGUMENT", `${label} 第 ${rowIndex + 1} 行第 ${columnIndex + 1} 列必须是字符串公式或空值（实际 ${typeof cell}）。`);
      }
    });
  });
}

function excelBlockWriteKinds(block = {}) {
  const kinds = [];
  if (block.values !== undefined) kinds.push("values");
  if (block.numberFormats !== undefined) kinds.push("numberFormats");
  if (collectFormulaCells(block.formulas).length) kinds.push("formulas");
  if (Array.isArray(block.formulaRanges) && block.formulaRanges.some((item) => collectFormulaCells(item?.formulas).length)) kinds.push("formulaRanges");
  const format = block.format && typeof block.format === "object" ? block.format : null;
  if (format && (format.fillColor || format.fontColor || format.fontName || typeof format.fontSize === "number"
    || typeof format.bold === "boolean" || format.horizontalAlignment || format.verticalAlignment
    || typeof format.wrapText === "boolean" || typeof format.rowHeight === "number"
    || typeof format.columnWidth === "number" || format.numberFormat || format.borderStyle || format.borderColor)) {
    kinds.push("format");
  }
  if (block.autofitColumns === true) kinds.push("autofitColumns");
  if (block.autofitRows === true) kinds.push("autofitRows");
  if (block.dataValidation) kinds.push("dataValidation");
  if (block.comment) kinds.push("comment");
  return kinds;
}

function excelBlockUnverifiedFields(block = {}) {
  const fields = [];
  if (block.comment) fields.push("comment");
  if (block.dataValidation) fields.push("dataValidation");
  if (block.autofitColumns === true) fields.push("autofitColumns");
  if (block.autofitRows === true) fields.push("autofitRows");
  const format = block.format && typeof block.format === "object" ? block.format : null;
  if (format) {
    if (format.merge !== undefined || format.unmerge !== undefined) fields.push("format.merge");
    if (format.autoFilter) fields.push("format.autoFilter");
    if (Object.prototype.hasOwnProperty.call(format, "freezePanes")) fields.push("format.freezePanes");
    if (format.autofitColumns) fields.push("format.autofitColumns");
    if (format.autofitRows) fields.push("format.autofitRows");
  }
  return fields;
}

// 稀疏公式矩阵：按行取最大连续段，整段一次写入；空洞绝不写入（避免清空既有内容）。
function writeExcelFormulaMatrix(range, formulas) {
  const cells = collectFormulaCells(formulas);
  if (!cells.length) return 0;
  const size = matrixSize(formulas);
  const total = size ? size.rows * size.columns : 0;
  if (size && cells.length === total) {
    range.formulas = formulas;
    return cells.length;
  }
  const byRow = new Map();
  for (const cell of cells) {
    if (!byRow.has(cell.rowIndex)) byRow.set(cell.rowIndex, []);
    byRow.get(cell.rowIndex).push(cell);
  }
  for (const rowIndex of [...byRow.keys()].sort((left, right) => left - right)) {
    const rowCells = byRow.get(rowIndex).slice().sort((left, right) => left.columnIndex - right.columnIndex);
    let start = 0;
    while (start < rowCells.length) {
      let end = start;
      while (end + 1 < rowCells.length && rowCells[end + 1].columnIndex === rowCells[end].columnIndex + 1) end += 1;
      const segment = rowCells.slice(start, end + 1);
      const first = range.getCell(rowIndex, segment[0].columnIndex);
      if (segment.length === 1) {
        first.formulas = [[segment[0].formula]];
      } else if (typeof first.getResizedRange === "function") {
        first.getResizedRange(0, segment.length - 1).formulas = [segment.map((cell) => cell.formula)];
      } else {
        for (const cell of segment) range.getCell(cell.rowIndex, cell.columnIndex).formulas = [[cell.formula]];
      }
      start = end + 1;
    }
  }
  return cells.length;
}

function excelCountFilledCells(values, formulas, text, rowCount, columnCount, cellFilter = null) {
  let count = 0;
  for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
    for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
      if (cellFilter && !cellFilter(rowIndex, columnIndex)) continue;
      if (isFilledCell(values?.[rowIndex]?.[columnIndex], formulas?.[rowIndex]?.[columnIndex], text?.[rowIndex]?.[columnIndex])) count += 1;
    }
  }
  return count;
}

function buildExcelBatchAssertions(records) {
  const collected = [];
  const push = (assertion) => collected.push(assertion);
  for (const record of records) {
    const { block, bounds, index } = record;
    const formulaCovered = new Set();
    if (Array.isArray(block.formulas)) {
      block.formulas.forEach((row, rowIndex) => {
        (Array.isArray(row) ? row : []).forEach((cell, columnIndex) => {
          if (typeof cell === "string" && cell !== "") formulaCovered.add(`${rowIndex},${columnIndex}`);
        });
      });
    }
    const cellAssertion = (rowIndex, columnIndex, field, expected, extra = {}) => push({
      blockIndex: index,
      sheetName: record.sheetName,
      bounds,
      absoluteRow: bounds.startRowIndex + rowIndex,
      absoluteColumn: bounds.startColumnIndex + columnIndex,
      address: cellAddressFromIndexes(bounds.startRowIndex + rowIndex, bounds.startColumnIndex + columnIndex),
      field,
      expected,
      rangeLevel: false,
      ...extra,
    });
    if (Array.isArray(block.values)) {
      block.values.forEach((row, rowIndex) => {
        (Array.isArray(row) ? row : []).forEach((cell, columnIndex) => {
          if (formulaCovered.has(`${rowIndex},${columnIndex}`)) return;
          cellAssertion(rowIndex, columnIndex, "value", cell);
        });
      });
    }
    if (Array.isArray(block.formulas)) {
      block.formulas.forEach((row, rowIndex) => {
        (Array.isArray(row) ? row : []).forEach((cell, columnIndex) => {
          if (typeof cell !== "string" || cell === "") return;
          cellAssertion(rowIndex, columnIndex, "formula", cell);
        });
      });
    }
    if (Array.isArray(block.numberFormats)) {
      block.numberFormats.forEach((row, rowIndex) => {
        (Array.isArray(row) ? row : []).forEach((cell, columnIndex) => {
          cellAssertion(rowIndex, columnIndex, "numberFormat", cell);
        });
      });
    }
    const format = block.format && typeof block.format === "object" ? block.format : null;
    if (format) {
      if (typeof format.numberFormat === "string" && format.numberFormat) {
        for (let rowIndex = 0; rowIndex < bounds.rowCount; rowIndex += 1) {
          for (let columnIndex = 0; columnIndex < bounds.columnCount; columnIndex += 1) {
            cellAssertion(rowIndex, columnIndex, "numberFormat", format.numberFormat);
          }
        }
      }
      const rangeAssertion = (field, expected) => push({
        blockIndex: index,
        sheetName: record.sheetName,
        bounds,
        absoluteRow: bounds.startRowIndex,
        absoluteColumn: bounds.startColumnIndex,
        address: excelBoundsLocalAddress(bounds),
        field,
        expected,
        rangeLevel: true,
      });
      for (const [property, field] of EXCEL_BATCH_VERIFIABLE_FORMAT_FIELDS) {
        if (format[property] === undefined) continue;
        rangeAssertion(field, format[property]);
      }
      const columnWidthInfo = resolveColumnWidth(format);
      if (columnWidthInfo) rangeAssertion("format.columnWidth", columnWidthInfo.appliedColumnWidth);
      for (const [, edgeKey] of EXCEL_BATCH_BORDER_EDGES) {
        if (format.borderStyle) rangeAssertion(`format.border.${edgeKey}.style`, format.borderStyle);
        if (format.borderColor) rangeAssertion(`format.border.${edgeKey}.color`, format.borderColor);
      }
    }
    for (const target of record.formulaTargets) {
      const cells = collectFormulaCells(target.item.formulas);
      const written = new Set(cells.map((cell) => `${cell.rowIndex},${cell.columnIndex}`));
      for (const cell of cells) {
        push({
          blockIndex: index,
          sheetName: record.sheetName,
          bounds: target.bounds,
          absoluteRow: target.bounds.startRowIndex + cell.rowIndex,
          absoluteColumn: target.bounds.startColumnIndex + cell.columnIndex,
          address: cellAddressFromIndexes(target.bounds.startRowIndex + cell.rowIndex, target.bounds.startColumnIndex + cell.columnIndex),
          field: "formula",
          expected: cell.formula,
          rangeLevel: false,
        });
      }
      const snapshot = target.snapshot;
      if (snapshot) {
        for (let rowIndex = 0; rowIndex < target.bounds.rowCount; rowIndex += 1) {
          for (let columnIndex = 0; columnIndex < target.bounds.columnCount; columnIndex += 1) {
            if (written.has(`${rowIndex},${columnIndex}`)) continue;
            push({
              blockIndex: index,
              sheetName: record.sheetName,
              bounds: target.bounds,
              absoluteRow: target.bounds.startRowIndex + rowIndex,
              absoluteColumn: target.bounds.startColumnIndex + columnIndex,
              address: cellAddressFromIndexes(target.bounds.startRowIndex + rowIndex, target.bounds.startColumnIndex + columnIndex),
              field: "value",
              expected: snapshot.values?.[rowIndex]?.[columnIndex] ?? null,
              rangeLevel: false,
              hole: true,
            });
            const beforeFormula = snapshot.formulas?.[rowIndex]?.[columnIndex];
            if (beforeFormula !== undefined && beforeFormula !== null && beforeFormula !== "") {
              push({
                blockIndex: index,
                sheetName: record.sheetName,
                bounds: target.bounds,
                absoluteRow: target.bounds.startRowIndex + rowIndex,
                absoluteColumn: target.bounds.startColumnIndex + columnIndex,
                address: cellAddressFromIndexes(target.bounds.startRowIndex + rowIndex, target.bounds.startColumnIndex + columnIndex),
                field: "formula",
                expected: beforeFormula,
                rangeLevel: false,
                hole: true,
              });
            }
          }
        }
      }
    }
  }
  // 同一断言键以最后一次写入为准。
  const deduped = new Map();
  for (const assertion of collected) {
    const key = assertion.rangeLevel
      ? `${String(assertion.sheetName).toLowerCase()}|${assertion.bounds.startRowIndex}|${assertion.bounds.startColumnIndex}|${assertion.bounds.rowCount}|${assertion.bounds.columnCount}|${assertion.field}`
      : `${String(assertion.sheetName).toLowerCase()}|${assertion.absoluteRow}|${assertion.absoluteColumn}|${assertion.field}`;
    deduped.set(key, assertion);
  }
  return [...deduped.values()];
}

function buildExcelBatchVerifyInput(assertions, explicitVerifyRanges = []) {
  const map = new Map();
  const ensure = (sheetName, bounds) => {
    const key = `${String(sheetName).toLowerCase()}|${bounds.startRowIndex}|${bounds.startColumnIndex}|${bounds.rowCount}|${bounds.columnCount}`;
    if (!map.has(key)) {
      map.set(key, {
        sheetName,
        address: excelBoundsLocalAddress(bounds),
        includeValues: false,
        includeFormulas: false,
        includeNumberFormats: false,
        includeFormats: false,
        required: true,
      });
    }
    return map.get(key);
  };
  for (const assertion of assertions) {
    const entry = ensure(assertion.sheetName, assertion.bounds);
    if (assertion.rangeLevel) entry.includeFormats = true;
    else if (assertion.field === "value") entry.includeValues = true;
    else if (assertion.field === "formula") entry.includeFormulas = true;
    else if (assertion.field === "numberFormat") entry.includeNumberFormats = true;
  }
  for (const item of Array.isArray(explicitVerifyRanges) ? explicitVerifyRanges : []) {
    if (!item?.address) continue;
    const key = `explicit|${String(item.sheetName || "").toLowerCase()}|${rangeLocalAddress(item.address).toUpperCase()}`;
    if (map.has(key)) {
      const existing = map.get(key);
      existing.includeValues = existing.includeValues || item.includeValues !== false;
      existing.includeFormulas = existing.includeFormulas || item.includeFormulas !== false;
      existing.includeNumberFormats = existing.includeNumberFormats || item.includeNumberFormats === true;
      existing.includeFormats = existing.includeFormats || item.includeFormats === true;
      continue;
    }
    map.set(key, {
      sheetName: item.sheetName,
      address: item.address,
      includeValues: item.includeValues !== false,
      includeFormulas: item.includeFormulas !== false,
      includeNumberFormats: item.includeNumberFormats === true,
      includeFormats: item.includeFormats === true,
      required: false,
    });
  }
  return [...map.values()];
}

function excelVerifiedCellActual(entry, bounds, assertion) {
  const rowOffset = assertion.absoluteRow - bounds.startRowIndex;
  const columnOffset = assertion.absoluteColumn - bounds.startColumnIndex;
  if (assertion.field === "value") return Array.isArray(entry.values) ? entry.values?.[rowOffset]?.[columnOffset] : undefined;
  if (assertion.field === "formula") return Array.isArray(entry.formulas) ? entry.formulas?.[rowOffset]?.[columnOffset] : undefined;
  if (assertion.field === "numberFormat") return Array.isArray(entry.numberFormats) ? entry.numberFormats?.[rowOffset]?.[columnOffset] : undefined;
  return undefined;
}

function excelVerifiedFormatActual(entry, field) {
  const formats = entry.formats;
  if (!formats || typeof formats !== "object") return undefined;
  if (field.startsWith("format.border.")) {
    const [, , edgeKey, property] = field.split(".");
    const border = formats.borders?.[edgeKey];
    return border ? border[property] : undefined;
  }
  const property = field.slice("format.".length);
  return formats[property];
}

function excelAssertionMatches(assertion, actual) {
  if (assertion.field === "value") return excelCellValuesEqual(assertion.expected, actual);
  if (assertion.field === "formula") return excelFormulaStringsEqual(assertion.expected, actual);
  if (assertion.field === "numberFormat") {
    return String(assertion.expected ?? "").trim().toLowerCase() === String(actual ?? "").trim().toLowerCase();
  }
  if (assertion.field.startsWith("format.")) {
    if (assertion.field.startsWith("format.border.")) {
      const property = assertion.field.split(".")[3];
      return excelFormatValuesEqual(property === "color" ? "borderColor" : "borderStyle", assertion.expected, actual);
    }
    return excelFormatValuesEqual(assertion.field.slice("format.".length), assertion.expected, actual);
  }
  return String(assertion.expected) === String(actual);
}

function compareExcelBatchAssertions(assertions, verifiedRanges) {
  const entries = (Array.isArray(verifiedRanges) ? verifiedRanges : []).map((entry) => ({
    entry,
    sheetName: String(entry?.sheetName || ""),
    bounds: excelBoundsFromRange({
      address: entry?.address || "",
      rowCount: Number(entry?.rowCount) || 1,
      columnCount: Number(entry?.columnCount) || 1,
    }),
  }));
  const sameSheet = (left, right) => String(left || "").toLowerCase() === String(right || "").toLowerCase();
  const findEntry = (assertion) => {
    if (assertion.rangeLevel) {
      return entries.find((item) => sameSheet(item.sheetName, assertion.sheetName)
        && item.bounds.startRowIndex === assertion.bounds.startRowIndex
        && item.bounds.startColumnIndex === assertion.bounds.startColumnIndex
        && item.bounds.rowCount === assertion.bounds.rowCount
        && item.bounds.columnCount === assertion.bounds.columnCount);
    }
    return entries.find((item) => sameSheet(item.sheetName, assertion.sheetName)
      && assertion.absoluteRow >= item.bounds.startRowIndex
      && assertion.absoluteRow < item.bounds.startRowIndex + item.bounds.rowCount
      && assertion.absoluteColumn >= item.bounds.startColumnIndex
      && assertion.absoluteColumn < item.bounds.startColumnIndex + item.bounds.columnCount);
  };
  const diffs = [];
  const perBlock = new Map();
  const blockStats = (blockIndex) => {
    if (!perBlock.has(blockIndex)) perBlock.set(blockIndex, { expected: 0, checked: 0, missing: 0, mismatch: 0 });
    return perBlock.get(blockIndex);
  };
  let checkedCount = 0;
  let missingCount = 0;
  let mismatchCount = 0;
  for (const assertion of assertions) {
    const stats = blockStats(assertion.blockIndex);
    stats.expected += 1;
    const found = findEntry(assertion);
    const actual = found
      ? (assertion.rangeLevel
        ? excelVerifiedFormatActual(found.entry, assertion.field)
        : excelVerifiedCellActual(found.entry, found.bounds, assertion))
      : undefined;
    if (!found || actual === undefined) {
      missingCount += 1;
      stats.missing += 1;
      if (diffs.length < EXCEL_BATCH_DIFF_LIMIT) {
        diffs.push({
          blockIndex: assertion.blockIndex,
          sheetName: assertion.sheetName,
          address: assertion.address,
          field: assertion.field,
          expected: assertion.expected,
          actual: null,
          code: "READBACK_MISSING",
        });
      }
      continue;
    }
    checkedCount += 1;
    stats.checked += 1;
    if (!excelAssertionMatches(assertion, actual)) {
      mismatchCount += 1;
      stats.mismatch += 1;
      if (diffs.length < EXCEL_BATCH_DIFF_LIMIT) {
        diffs.push({
          blockIndex: assertion.blockIndex,
          sheetName: assertion.sheetName,
          address: assertion.address,
          field: assertion.field,
          expected: assertion.expected,
          actual,
          code: "MISMATCH",
        });
      }
    }
  }
  return {
    expectedCount: assertions.length,
    checkedCount,
    missingCount,
    mismatchCount,
    diffs,
    truncated: missingCount + mismatchCount > diffs.length,
    perBlock,
  };
}

function excelBatchBlockResult(record, overrides = {}) {
  return {
    index: record.index,
    type: "block",
    sheetName: record.sheetName || record.sheetNameInput || "active",
    address: record.localAddress || record.block?.address || "",
    ok: false,
    written: false,
    formatted: false,
    dataValidationSet: false,
    commented: false,
    ...overrides,
  };
}

async function reconcileExcelBatchTargets(records) {
  const targets = [];
  for (const record of records) {
    if (!record.sheetName || !record.bounds) continue;
    targets.push({
      sheetName: record.sheetName,
      address: excelBoundsLocalAddress(record.bounds),
      includeValues: true,
      includeFormulas: true,
      includeNumberFormats: true,
    });
    for (const target of record.formulaTargets || []) {
      if (!target.bounds) continue;
      targets.push({
        sheetName: record.sheetName,
        address: excelBoundsLocalAddress(target.bounds),
        includeValues: true,
        includeFormulas: true,
        includeNumberFormats: true,
      });
    }
  }
  if (!targets.length) return { ok: true, ranges: [], note: "no targets to reconcile" };
  try {
    const ranges = await Excel.run(async (context) => {
      const entries = scheduleExcelVerifyRanges(context, targets);
      await context.sync();
      return collectExcelVerifyRanges(entries);
    });
    return { ok: true, ranges };
  } catch (error) {
    return { ok: false, ranges: [], error: { code: error?.code || "RECONCILIATION_FAILED", message: formatOfficeError(error) } };
  }
}

async function excelWriteBlocksBatch(input, blocks) {
  if (input.continueOnError === true) {
    throw excelBatchError(
      "BATCH_MODE_CONFLICT",
      "verifyAfterBatch=true 使用严格全或无批次，不支持 continueOnError；请去掉 continueOnError，或设置 verifyAfterBatch=false 走逐块路径。",
      { verifyAfterBatch: true, continueOnError: true },
    );
  }
  blocks.forEach((block, index) => {
    if (!block || typeof block !== "object") throw excelBatchError("INVALID_ARGUMENT", `blocks[${index}] 必须是对象。`);
    if (typeof block.address !== "string" || !block.address.trim()) {
      throw excelBatchError("INVALID_ARGUMENT", `blocks[${index}].address 必填且必须是非空字符串。`);
    }
    if (block.sheetName !== undefined && typeof block.sheetName !== "string") {
      throw excelBatchError("INVALID_ARGUMENT", `blocks[${index}].sheetName 必须是字符串。`);
    }
    assertExcelMatrixShape(`blocks[${index}].values`, block.values);
    assertExcelFormulaMatrix(`blocks[${index}].formulas`, block.formulas);
    assertExcelMatrixShape(`blocks[${index}].numberFormats`, block.numberFormats);
    if (block.formulaRanges !== undefined) {
      if (!Array.isArray(block.formulaRanges)) throw excelBatchError("INVALID_ARGUMENT", `blocks[${index}].formulaRanges 必须是数组。`);
      block.formulaRanges.forEach((item, itemIndex) => {
        if (!item || typeof item.address !== "string" || !item.address.trim()) {
          throw excelBatchError("INVALID_ARGUMENT", `blocks[${index}].formulaRanges[${itemIndex}].address 必填。`);
        }
        assertExcelFormulaMatrix(`blocks[${index}].formulaRanges[${itemIndex}].formulas`, item.formulas);
      });
    }
  });

  const batchId = `excel-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
  const startedAt = Date.now();
  const timings = { preflightMs: 0, writeMs: 0, verifyMs: 0 };
  const records = blocks.map((block, index) => ({
    index,
    block,
    sheetNameInput: block.sheetName || "",
    confirmed: block.overwriteConfirmed === true || input.overwriteConfirmed === true,
    writeKinds: excelBlockWriteKinds(block),
    unverifiedFields: excelBlockUnverifiedFields(block),
    formulaTargets: [],
    failure: null,
  }));
  const failRecord = (record, code, message, details = null) => {
    if (!record.failure) record.failure = { code, message, details };
  };

  let phase = "preflight";
  let syncCount = 0;
  let outcome = null;
  try {
    outcome = await Excel.run(async (context) => {
      const preflightStartedAt = Date.now();
      // ---- 阶段 1：只读预检，一次加载、一次 sync ----
      for (const record of records) {
        const { block } = record;
        try {
          record.sheet = record.sheetNameInput
            ? context.workbook.worksheets.getItem(record.sheetNameInput)
            : context.workbook.worksheets.getActiveWorksheet();
        } catch (error) {
          failRecord(record, "SHEET_NOT_FOUND", `无法解析工作表 ${record.sheetNameInput}：${formatOfficeError(error)}`, { sheetName: record.sheetNameInput });
          continue;
        }
        try {
          record.sheet.load("name");
          record.mainRange = record.sheet.getRange(block.address);
        } catch (error) {
          const sheetMissing = isExcelSheetNotFoundError(error);
          failRecord(
            record,
            sheetMissing ? "SHEET_NOT_FOUND" : "INVALID_ADDRESS",
            sheetMissing
              ? `无法解析工作表 ${record.sheetNameInput}：${formatOfficeError(error)}`
              : `无法解析地址 ${block.address}：${formatOfficeError(error)}`,
            sheetMissing ? { sheetName: record.sheetNameInput } : { address: block.address },
          );
          continue;
        }
        const fields = ["address", "rowCount", "columnCount"];
        if (!record.confirmed) fields.push("values", "formulas", "text");
        record.mainRange.load(fields);
        for (const item of Array.isArray(block.formulaRanges) ? block.formulaRanges : []) {
          try {
            const targetRange = record.sheet.getRange(item.address);
            targetRange.load(["address", "rowCount", "columnCount", "values", "formulas", "text"]);
            record.formulaTargets.push({ item, range: targetRange });
          } catch (error) {
            const sheetMissing = isExcelSheetNotFoundError(error);
            failRecord(
              record,
              sheetMissing ? "SHEET_NOT_FOUND" : "INVALID_ADDRESS",
              sheetMissing
                ? `无法解析工作表 ${record.sheetNameInput}：${formatOfficeError(error)}`
                : `无法解析 formulaRanges 地址 ${item.address}：${formatOfficeError(error)}`,
              sheetMissing ? { sheetName: record.sheetNameInput } : { address: item.address },
            );
          }
        }
        if (block.dataValidation && !record.mainRange.dataValidation) {
          failRecord(record, "API_UNAVAILABLE", "Excel data validation API is unavailable in this Office host.");
        }
        if (block.comment && (!context.workbook.comments || typeof context.workbook.comments.add !== "function")) {
          failRecord(record, "API_UNAVAILABLE", "Excel comments API is unavailable in this Office host.");
        }
      }
      await context.sync();
      syncCount += 1;

      for (const record of records) {
        if (record.failure) continue;
        const { block } = record;
        record.sheetName = record.sheet.name;
        record.localAddress = rangeLocalAddress(record.mainRange.address);
        record.bounds = excelBoundsFromRange(record.mainRange);
        try {
          assertMatrixFits(`blocks[${record.index}].values`, block.values, record.mainRange, block);
          assertMatrixFits(`blocks[${record.index}].formulas`, block.formulas, record.mainRange, block);
          assertMatrixFits(`blocks[${record.index}].numberFormats`, block.numberFormats, record.mainRange, block);
        } catch (error) {
          failRecord(record, error.code || "RANGE_SIZE_MISMATCH", formatOfficeError(error), error.details || null);
          continue;
        }
        let formulaRangeNonEmptyCellCount = 0;
        for (const target of record.formulaTargets) {
          target.bounds = excelBoundsFromRange(target.range);
          target.snapshot = {
            values: target.range.values,
            formulas: target.range.formulas,
            text: target.range.text,
          };
          const cells = collectFormulaCells(target.item.formulas);
          const outOfBounds = cells.find((cell) => cell.rowIndex >= target.bounds.rowCount || cell.columnIndex >= target.bounds.columnCount);
          if (outOfBounds) {
            failRecord(record, "RANGE_SIZE_MISMATCH", `formulaRanges ${target.item.address} 的公式矩阵超出目标区域 ${target.bounds.rowCount}x${target.bounds.columnCount}。`, {
              label: `blocks[${record.index}].formulaRanges`,
              address: target.item.address,
              expectedRows: target.bounds.rowCount,
              expectedCols: target.bounds.columnCount,
              rowIndex: outOfBounds.rowIndex,
              columnIndex: outOfBounds.columnIndex,
            });
            break;
          }
          if (!record.confirmed) {
            const written = new Set(cells.map((cell) => `${cell.rowIndex},${cell.columnIndex}`));
            formulaRangeNonEmptyCellCount += excelCountFilledCells(
              target.snapshot.values,
              target.snapshot.formulas,
              target.snapshot.text,
              target.bounds.rowCount,
              target.bounds.columnCount,
              (rowIndex, columnIndex) => written.has(`${rowIndex},${columnIndex}`),
            );
          }
        }
        if (record.failure) continue;
        if (!record.confirmed) {
          const nonEmptyCellCount = excelCountFilledCells(
            record.mainRange.values,
            record.mainRange.formulas,
            record.mainRange.text,
            record.bounds.rowCount,
            record.bounds.columnCount,
          );
          if (nonEmptyCellCount > 0 || formulaRangeNonEmptyCellCount > 0) {
            failRecord(
              record,
              "TARGET_RANGE_NOT_EMPTY",
              `Target ranges contain non-empty cells (${nonEmptyCellCount} in the main range, ${formulaRangeNonEmptyCellCount} in formulaRanges). Set overwriteConfirmed=true to write.`,
              { sheetName: record.sheetName, address: record.localAddress, nonEmptyCellCount, formulaRangeNonEmptyCellCount },
            );
          }
        }
      }

      // ---- 跨块冲突：重复 / 重叠的内容写入目标 ----
      const contentTargets = [];
      for (const record of records) {
        if (record.failure) continue;
        const writesContent = record.writeKinds.includes("values") || record.writeKinds.includes("formulas");
        if (writesContent) contentTargets.push({ record, bounds: record.bounds, label: record.localAddress });
        for (const target of record.formulaTargets) {
          if (!target.bounds) continue;
          if (!collectFormulaCells(target.item.formulas).length) continue;
          contentTargets.push({ record, bounds: target.bounds, label: target.item.address });
        }
      }
      for (let leftIndex = 0; leftIndex < contentTargets.length; leftIndex += 1) {
        for (let rightIndex = leftIndex + 1; rightIndex < contentTargets.length; rightIndex += 1) {
          const left = contentTargets[leftIndex];
          const right = contentTargets[rightIndex];
          if (String(left.record.sheetName).toLowerCase() !== String(right.record.sheetName).toLowerCase()) continue;
          const sameAddress = excelBoundsLocalAddress(left.bounds) === excelBoundsLocalAddress(right.bounds);
          if (sameAddress) {
            const message = `批次内存在重复写入目标 ${left.record.sheetName}!${left.label}。`;
            failRecord(left.record, "DUPLICATE_BATCH_TARGET", message, { sheetName: left.record.sheetName, address: left.label });
            failRecord(right.record, "DUPLICATE_BATCH_TARGET", message, { sheetName: right.record.sheetName, address: right.label });
          } else if (excelBoundsIntersect(left.bounds, right.bounds)) {
            const message = `批次内存在重叠写入目标 ${left.record.sheetName}!${left.label} 与 ${right.label}。`;
            failRecord(left.record, "OVERLAPPING_BATCH_TARGET", message, { sheetName: left.record.sheetName, address: left.label, otherAddress: right.label });
            failRecord(right.record, "OVERLAPPING_BATCH_TARGET", message, { sheetName: right.record.sheetName, address: right.label, otherAddress: left.label });
          }
        }
      }
      timings.preflightMs = Date.now() - preflightStartedAt;

      if (records.some((record) => record.failure)) {
        return { kind: "preflight_failed" };
      }

      // ---- 阶段 2：冻结计划后一次性排队写入 ----
      phase = "write";
      const writeStartedAt = Date.now();
      for (const record of records) {
        const { block, mainRange, sheet } = record;
        if (block.values) mainRange.values = block.values;
        if (block.numberFormats) mainRange.numberFormat = block.numberFormats;
        const formulaCellsWritten = writeExcelFormulaMatrix(mainRange, block.formulas);
        let formulaRangesWritten = 0;
        for (const target of record.formulaTargets) {
          formulaRangesWritten += writeExcelFormulaMatrix(target.range, target.item.formulas);
        }
        if (block.format) applyExcelFormatToRange(mainRange, sheet, block.format);
        if (block.autofitColumns === true) mainRange.format.autofitColumns();
        if (block.autofitRows === true) mainRange.format.autofitRows();
        if (block.dataValidation) {
          if (block.dataValidation.clear) mainRange.dataValidation.clear();
          else {
            if (block.dataValidation.rule) mainRange.dataValidation.rule = block.dataValidation.rule;
            if (block.dataValidation.prompt) mainRange.dataValidation.prompt = block.dataValidation.prompt;
            if (block.dataValidation.errorAlert) mainRange.dataValidation.errorAlert = block.dataValidation.errorAlert;
            if (typeof block.dataValidation.ignoreBlanks === "boolean") mainRange.dataValidation.ignoreBlanks = block.dataValidation.ignoreBlanks;
          }
        }
        if (block.comment) {
          const commentText = typeof block.comment === "string" ? block.comment : block.comment.text || "";
          context.workbook.comments.add(mainRange.address, commentText);
        }
        record.writeInfo = { formulaCellsWritten, formulaRangesWritten };
      }
      const assertions = buildExcelBatchAssertions(records);
      await context.sync();
      syncCount += 1;
      timings.writeMs = Date.now() - writeStartedAt;
      for (const record of records) {
        if (record.block.dataValidation) rememberExcelDataValidation(record.sheetName, record.mainRange.address, record.block.dataValidation);
      }

      // ---- 阶段 3：必验集回读验证 ----
      phase = "verify";
      const verifyStartedAt = Date.now();
      const verifyInput = buildExcelBatchVerifyInput(assertions, input.verifyRanges);
      const entries = scheduleExcelVerifyRanges(context, verifyInput);
      await context.sync();
      syncCount += 1;
      const verifiedRanges = collectExcelVerifyRanges(entries);
      timings.verifyMs = Date.now() - verifyStartedAt;
      return { kind: "written", assertions, verifiedRanges };
    });
  } catch (error) {
    if (phase === "preflight") {
      const message = `批次预检在宿主侧失败，整批未写入：${formatOfficeError(error)}`;
      return {
        host: "Excel",
        batchId,
        mode: "strict-batch",
        verifyAfterBatch: true,
        blockCount: blocks.length,
        processedBlockCount: 0,
        status: "preflight_failed",
        blocksOk: false,
        results: records.map((record) => excelBatchBlockResult(record, {
          skipped: true,
          error: { code: "PREFLIGHT_HOST_ERROR", message, details: null },
        })),
        verification: {
          ok: false,
          status: "not_requested",
          expectedCount: 0,
          checkedCount: 0,
          missingCount: 0,
          mismatchCount: 0,
          diffs: [],
          truncated: false,
          ranges: [],
          unverifiedFields: [],
          error: { code: error?.code || "PREFLIGHT_HOST_ERROR", message: formatOfficeError(error) },
        },
        syncCount,
        timings,
        totalMs: Date.now() - startedAt,
      };
    }
    if (phase === "write") {
      const reconciliation = await reconcileExcelBatchTargets(records);
      return {
        host: "Excel",
        batchId,
        mode: "strict-batch",
        verifyAfterBatch: true,
        blockCount: blocks.length,
        processedBlockCount: 0,
        status: "write_aborted",
        blocksOk: false,
        results: records.map((record) => excelBatchBlockResult(record, {
          unknown: true,
          error: {
            code: error?.code || "WRITE_ABORTED",
            message: `写入阶段失败，宿主未提交本批排队操作：${formatOfficeError(error)}`,
            details: null,
          },
        })),
        verification: {
          ok: false,
          status: "error",
          expectedCount: 0,
          checkedCount: 0,
          missingCount: 0,
          mismatchCount: 0,
          diffs: [],
          truncated: false,
          ranges: [],
          unverifiedFields: [],
          error: { code: error?.code || "WRITE_ABORTED", message: formatOfficeError(error) },
        },
        reconciliation,
        syncCount,
        timings,
        totalMs: Date.now() - startedAt,
      };
    }
    // verify 阶段失败：写入已提交，必须如实报告未验证。
    return {
      host: "Excel",
      batchId,
      mode: "strict-batch",
      verifyAfterBatch: true,
      blockCount: blocks.length,
      processedBlockCount: records.length,
      status: "verification_error",
      blocksOk: false,
      results: records.map((record) => excelBatchBlockResult(record, {
        written: record.writeKinds.length > 0,
        ok: false,
        error: { code: error?.code || "VERIFICATION_FAILED", message: formatOfficeError(error), details: null },
      })),
      verification: {
        ok: false,
        status: "error",
        expectedCount: 0,
        checkedCount: 0,
        missingCount: 0,
        mismatchCount: 0,
        diffs: [],
        truncated: false,
        ranges: [],
        unverifiedFields: [],
        error: { code: error?.code || "VERIFICATION_FAILED", message: formatOfficeError(error) },
      },
      syncCount,
      timings,
      totalMs: Date.now() - startedAt,
    };
  }

  if (outcome.kind === "preflight_failed") {
    return {
      host: "Excel",
      batchId,
      mode: "strict-batch",
      verifyAfterBatch: true,
      blockCount: blocks.length,
      processedBlockCount: 0,
      status: "preflight_failed",
      blocksOk: false,
      results: records.map((record) => excelBatchBlockResult(record, record.failure
        ? { error: record.failure }
        : {
          skipped: true,
          error: { code: "BATCH_PREFLIGHT_ABORTED", message: "批次预检未通过，整批未写入。", details: null },
        })),
      verification: {
        ok: false,
        status: "not_requested",
        expectedCount: 0,
        checkedCount: 0,
        missingCount: 0,
        mismatchCount: 0,
        diffs: [],
        truncated: false,
        ranges: [],
        unverifiedFields: [],
      },
      syncCount,
      timings,
      totalMs: Date.now() - startedAt,
    };
  }

  const comparison = compareExcelBatchAssertions(outcome.assertions, outcome.verifiedRanges);
  const unverifiedFields = [...new Set(records.flatMap((record) => record.unverifiedFields))].sort();
  const writesScheduled = records.some((record) => record.writeKinds.length > 0);
  let status;
  if (!writesScheduled) status = "no_op";
  else if (comparison.missingCount > 0 || comparison.mismatchCount > 0) status = "mismatch";
  else if (unverifiedFields.length > 0 || comparison.expectedCount === 0) status = "unsupported";
  else status = "passed";

  const results = records.map((record) => {
    const stats = comparison.perBlock.get(record.index) || { expected: 0, checked: 0, missing: 0, mismatch: 0 };
    const nothingToWrite = record.writeKinds.length === 0;
    const ok = !nothingToWrite && stats.missing === 0 && stats.mismatch === 0 && record.unverifiedFields.length === 0;
    const base = excelBatchBlockResult(record, {
      ok,
      written: record.writeKinds.length > 0,
      formatted: record.writeKinds.includes("format"),
      dataValidationSet: Boolean(record.block.dataValidation && !record.block.dataValidation.clear),
      commented: Boolean(record.block.comment),
      formulaCellsWritten: record.writeInfo?.formulaCellsWritten ?? 0,
      formulaRangesWritten: record.writeInfo?.formulaRangesWritten ?? 0,
      assertions: stats,
      unverifiedFields: record.unverifiedFields,
    });
    if (record.block.dataValidation) base.dataValidationCleared = Boolean(record.block.dataValidation.clear);
    if (record.block.autofitColumns === true) base.autofitColumns = true;
    if (record.block.autofitRows === true) base.autofitRows = true;
    if (nothingToWrite) {
      base.error = { code: "NOTHING_TO_WRITE", message: "该块没有可写入字段。", details: null };
    } else if (!ok) {
      base.error = {
        code: stats.missing > 0 ? "READBACK_MISSING" : (stats.mismatch > 0 ? "VERIFICATION_MISMATCH" : "UNVERIFIED_FIELDS"),
        message: stats.missing > 0
          ? "回读缺失，无法确认写入结果。"
          : (stats.mismatch > 0 ? "回读与预期不一致。" : `存在无法验证的写入字段：${record.unverifiedFields.join(", ")}`),
        details: null,
      };
    }
    return base;
  });

  return {
    host: "Excel",
    batchId,
    mode: "strict-batch",
    verifyAfterBatch: true,
    blockCount: blocks.length,
    processedBlockCount: results.length,
    status,
    blocksOk: status === "passed" && results.every((item) => item.ok),
    results,
    verification: {
      ok: status === "passed",
      status,
      expectedCount: comparison.expectedCount,
      checkedCount: comparison.checkedCount,
      missingCount: comparison.missingCount,
      mismatchCount: comparison.mismatchCount,
      diffs: comparison.diffs,
      truncated: comparison.truncated,
      ranges: outcome.verifiedRanges,
      unverifiedFields,
    },
    syncCount,
    timings,
    totalMs: Date.now() - startedAt,
  };
}

async function excelWriteBlocks(input = {}) {
  const blocks = Array.isArray(input.blocks) ? input.blocks : [];
  if (blocks.length === 0) throw new Error("blocks is required and must contain at least one block.");
  if (input.verifyAfterBatch === true) return excelWriteBlocksBatch(input, blocks);
  const results = [];
  for (let index = 0; index < blocks.length; index += 1) {
    const block = blocks[index] || {};
    const result = { index, type: "block", sheetName: block.sheetName || "active", address: block.address || "", ok: false, written: false, formatted: false, dataValidationSet: false, commented: false };
    try {
      await Excel.run(async (context) => {
        if (!block.address) throw new Error("block.address is required.");
        const sheet = block.sheetName ? context.workbook.worksheets.getItem(block.sheetName) : context.workbook.worksheets.getActiveWorksheet();
        const range = sheet.getRange(block.address);
        sheet.load("name");
        const confirmed = block.overwriteConfirmed === true || input.overwriteConfirmed === true;
        const preview = await previewWriteRange(range, block, confirmed ? null : sheet);
        if (!confirmed && preview.willOverwrite) {
          const error = new Error(`Target ranges contain non-empty cells (${preview.nonEmptyCellCount} in the main range, ${preview.formulaRangeNonEmptyCellCount} in formulaRanges). Set overwriteConfirmed=true to write.`);
          error.code = "TARGET_RANGE_NOT_EMPTY";
          error.details = { sheetName: block.sheetName || "", address: block.address, nonEmptyCellCount: preview.nonEmptyCellCount, formulaRangeNonEmptyCellCount: preview.formulaRangeNonEmptyCellCount };
          throw error;
        }
        if (block.dataValidation && !range.dataValidation) throw new Error("Excel data validation API is unavailable in this Office host.");
        if (block.comment && (!context.workbook.comments || typeof context.workbook.comments.add !== "function")) throw new Error("Excel comments API is unavailable in this Office host.");
        if (block.values) range.values = block.values;
        if (block.numberFormats) range.numberFormat = block.numberFormats;
        const formulaCellsWritten = writeFormulaCells(range, block.formulas);
        const formulaRangesWritten = writeFormulaRanges(sheet, block.formulaRanges);
        if (block.format) applyExcelFormatToRange(range, sheet, block.format);
        if (block.autofitColumns === true) range.format.autofitColumns();
        if (block.autofitRows === true) range.format.autofitRows();
        if (block.dataValidation) {
          if (block.dataValidation.clear) range.dataValidation.clear();
          else {
            if (block.dataValidation.rule) range.dataValidation.rule = block.dataValidation.rule;
            if (block.dataValidation.prompt) range.dataValidation.prompt = block.dataValidation.prompt;
            if (block.dataValidation.errorAlert) range.dataValidation.errorAlert = block.dataValidation.errorAlert;
            if (typeof block.dataValidation.ignoreBlanks === "boolean") range.dataValidation.ignoreBlanks = block.dataValidation.ignoreBlanks;
          }
        }
        if (block.comment) {
          const commentText = typeof block.comment === "string" ? block.comment : block.comment.text || "";
          context.workbook.comments.add(range.address, commentText);
        }
        await context.sync();
        if (block.dataValidation) rememberExcelDataValidation(sheet.name, range.address, block.dataValidation);
        Object.assign(result, { ok: true, sheetName: sheet.name, address: range.address, rowCount: range.rowCount, columnCount: range.columnCount, written: Boolean(block.values || formulaCellsWritten || formulaRangesWritten), formatted: Boolean(block.format), dataValidationSet: Boolean(block.dataValidation && !block.dataValidation.clear), commented: Boolean(block.comment), formulaCellsWritten, formulaRangesWritten });
        if (block.dataValidation) result.dataValidationCleared = Boolean(block.dataValidation.clear);
        if (block.autofitColumns === true) result.autofitColumns = true;
        if (block.autofitRows === true) result.autofitRows = true;
      });
    } catch (error) {
      result.error = { code: error.code || "BLOCK_FAILED", message: formatOfficeError(error), details: error.details || null };
    }
    results.push(result);
    if (!result.ok && input.continueOnError !== true) break;
  }
  let verification = null;
  if (results.some((result) => result.ok) && Array.isArray(input.verifyRanges) && input.verifyRanges.length) {
    try {
      verification = { ok: true, ranges: await Excel.run((context) => verifyExcelWriteRanges(context, input.verifyRanges)) };
    } catch (error) {
      verification = { ok: false, ranges: [], error: { code: error.code || "VERIFICATION_FAILED", message: formatOfficeError(error), details: error.details || null } };
    }
  }
  return { host: "Excel", blockCount: blocks.length, processedBlockCount: results.length, blocksOk: results.length === blocks.length && results.every((item) => item.ok) && verification?.ok !== false, results, ...(verification ? { verification } : {}) };
}

async function wordReadSelection() {
  return Word.run(async (context) => {
    const range = context.document.getSelection();
    range.load(["text"]);
    await context.sync();
    return {
      host: "Word",
      text: range.text,
      length: range.text.length,
    };
  });
}

async function wordInsertText(input) {
  return Word.run(async (context) => {
    const range = context.document.getSelection();
    const inserted = range.insertText(input.text || "", input.insertLocation || Word.InsertLocation.replace);
    if (input.selectInserted) inserted.select();
    await context.sync();
    return {
      host: "Word",
      inserted: true,
      length: (input.text || "").length,
      insertLocation: input.insertLocation || "Replace",
      selected: Boolean(input.selectInserted),
    };
  });
}

function applyWordInlinePictureProperties(picture, input = {}, applied = [], unsupported = [], warnings = []) {
  if (typeof input.width === "number") {
    try {
      picture.width = input.width;
      applied.push("width");
    } catch (error) {
      warnings.push(`width: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.height === "number") {
    try {
      picture.height = input.height;
      applied.push("height");
    } catch (error) {
      warnings.push(`height: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.lockAspectRatio === "boolean") {
    try {
      picture.lockAspectRatio = input.lockAspectRatio;
      applied.push("lockAspectRatio");
    } catch (error) {
      unsupported.push("lockAspectRatio");
      warnings.push(`lockAspectRatio: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.altTextTitle === "string") {
    try {
      picture.altTextTitle = input.altTextTitle;
      applied.push("altTextTitle");
    } catch (error) {
      unsupported.push("altTextTitle");
      warnings.push(`altTextTitle: ${formatOfficeError(error)}`);
    }
  }
  if (typeof input.altTextDescription === "string") {
    try {
      picture.altTextDescription = input.altTextDescription;
      applied.push("altTextDescription");
    } catch (error) {
      unsupported.push("altTextDescription");
      warnings.push(`altTextDescription: ${formatOfficeError(error)}`);
    }
  }
}

async function getWordInlinePictureTarget(context, target = "Selection", warnings = []) {
  if (target === "Selection") {
    const selection = context.document.getSelection();
    if (!selection.inlinePictures) {
      return { picture: null, source: "Selection", reason: "selection.inlinePictures unavailable" };
    }
    const pictures = selection.inlinePictures;
    pictures.load("items");
    try {
      await context.sync();
      if (pictures.items?.length) return { picture: pictures.items[0], source: "Selection", pictureCount: pictures.items.length };
    } catch (error) {
      warnings.push(`selection.inlinePictures: ${formatOfficeError(error)}`);
    }
    return { picture: null, source: "Selection", pictureCount: pictures.items?.length || 0, reason: "no inline picture in selection" };
  }
  const bodyPictures = context.document.body.inlinePictures;
  if (!bodyPictures) return { picture: null, source: "First", reason: "body.inlinePictures unavailable" };
  bodyPictures.load("items");
  try {
    await context.sync();
    if (bodyPictures.items?.length) return { picture: bodyPictures.items[0], source: "First", pictureCount: bodyPictures.items.length };
  } catch (error) {
    warnings.push(`body.inlinePictures: ${formatOfficeError(error)}`);
  }
  return { picture: null, source: "First", pictureCount: bodyPictures.items?.length || 0, reason: "no inline picture in document" };
}

async function wordInsertImage(input) {
  return Word.run(async (context) => {
    const warnings = [];
    const unsupported = [];
    const applied = [];
    const range = context.document.getSelection();
    if (typeof range.insertInlinePictureFromBase64 !== "function") {
      return {
        host: "Word",
        inserted: false,
        unsupported: ["insertInlinePictureFromBase64"],
        warnings: ["Word inline picture insertion is unavailable in this Office host."],
      };
    }
    const imageBase64 = imageBase64FromInput(input);
    const inserted = range.insertInlinePictureFromBase64(imageBase64, input.insertLocation || Word.InsertLocation.replace);
    applyWordInlinePictureProperties(inserted, input, applied, unsupported, warnings);
    if (input.selectInserted && typeof inserted.select === "function") {
      try {
        inserted.select();
        applied.push("select");
      } catch (error) {
        warnings.push(`select: ${formatOfficeError(error)}`);
      }
    }
    try {
      inserted.load(["width", "height", "altTextTitle", "altTextDescription"]);
    } catch (error) {
      warnings.push(`inlinePicture.load: ${formatOfficeError(error)}`);
    }
    await context.sync();
    return {
      host: "Word",
      inserted: true,
      image: true,
      insertLocation: input.insertLocation || "Replace",
      width: safeReadWordProperty(inserted, "width", warnings, "inlinePicture.width"),
      height: safeReadWordProperty(inserted, "height", warnings, "inlinePicture.height"),
      altTextTitle: safeReadWordProperty(inserted, "altTextTitle", warnings, "inlinePicture.altTextTitle"),
      altTextDescription: safeReadWordProperty(inserted, "altTextDescription", warnings, "inlinePicture.altTextDescription"),
      selected: Boolean(input.selectInserted),
      applied,
      unsupported,
      warnings,
    };
  });
}

async function wordFormatImage(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const unsupported = [];
    const applied = [];
    const target = input.target || "Selection";
    const resolved = await getWordInlinePictureTarget(context, target, warnings);
    if (!resolved.picture) {
      const error = new Error(`Word image not found for target ${target}.`);
      error.code = "IMAGE_NOT_FOUND";
      error.details = {
        target,
        source: resolved.source,
        pictureCount: resolved.pictureCount || 0,
        reason: resolved.reason || "",
        warnings,
      };
      throw error;
    }
    const picture = resolved.picture;
    applyWordInlinePictureProperties(picture, input, applied, unsupported, warnings);
    if (input.select && typeof picture.select === "function") {
      try {
        picture.select();
        applied.push("select");
      } catch (error) {
        warnings.push(`select: ${formatOfficeError(error)}`);
      }
    }
    try {
      picture.load(["width", "height", "altTextTitle", "altTextDescription"]);
    } catch (error) {
      warnings.push(`inlinePicture.load: ${formatOfficeError(error)}`);
    }
    await context.sync();
    return {
      host: "Word",
      formatted: true,
      image: true,
      target,
      source: resolved.source,
      width: safeReadWordProperty(picture, "width", warnings, "inlinePicture.width"),
      height: safeReadWordProperty(picture, "height", warnings, "inlinePicture.height"),
      altTextTitle: safeReadWordProperty(picture, "altTextTitle", warnings, "inlinePicture.altTextTitle"),
      altTextDescription: safeReadWordProperty(picture, "altTextDescription", warnings, "inlinePicture.altTextDescription"),
      selected: Boolean(input.select),
      applied,
      unsupported,
      warnings,
    };
  });
}

async function wordDeleteImage(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const target = input.target || "Selection";
    const resolved = await getWordInlinePictureTarget(context, target, warnings);
    if (!resolved.picture) {
      const error = new Error(`Word image not found for target ${target}.`);
      error.code = "IMAGE_NOT_FOUND";
      error.details = {
        target,
        source: resolved.source,
        pictureCount: resolved.pictureCount || 0,
        reason: resolved.reason || "",
        warnings,
      };
      throw error;
    }
    const picture = resolved.picture;
    try {
      picture.load(["width", "height", "altTextTitle", "altTextDescription"]);
      await context.sync();
    } catch (error) {
      warnings.push(`inlinePicture.load before delete: ${formatOfficeError(error)}`);
    }
    const before = {
      width: safeReadWordProperty(picture, "width", warnings, "inlinePicture.width"),
      height: safeReadWordProperty(picture, "height", warnings, "inlinePicture.height"),
      altTextTitle: safeReadWordProperty(picture, "altTextTitle", warnings, "inlinePicture.altTextTitle"),
      altTextDescription: safeReadWordProperty(picture, "altTextDescription", warnings, "inlinePicture.altTextDescription"),
    };
    if (typeof picture.delete !== "function") {
      return {
        host: "Word",
        deleted: false,
        image: true,
        target,
        source: resolved.source,
        before,
        unsupported: ["inlinePicture.delete"],
        warnings: [...warnings, "Word inlinePicture.delete is unavailable in this Office host."],
      };
    }
    picture.delete();
    await context.sync();
    return {
      host: "Word",
      deleted: true,
      image: true,
      target,
      source: resolved.source,
      before,
      warnings,
    };
  });
}

function applyWordRangeFormatting(range, input) {
  if (input.style) range.style = input.style;
  if (input.styleBuiltIn) range.styleBuiltIn = input.styleBuiltIn;
  if (input.fontName) range.font.name = input.fontName;
  if (typeof input.fontSize === "number") range.font.size = input.fontSize;
  if (input.fontColor) range.font.color = input.fontColor;
  if (input.highlightColor) range.font.highlightColor = input.highlightColor;
  if (typeof input.bold === "boolean") range.font.bold = input.bold;
  if (typeof input.italic === "boolean") range.font.italic = input.italic;
  if (Object.prototype.hasOwnProperty.call(input, "underline")) {
    if (typeof input.underline === "boolean") {
      range.font.underline = input.underline
        ? Word.UnderlineType?.single || "Single"
        : Word.UnderlineType?.none || "None";
    } else {
      range.font.underline = input.underline;
    }
  }
}

const WORD_PARAGRAPH_FORMAT_FIELDS = [
  "alignment",
  "leftIndent",
  "rightIndent",
  "firstLineIndent",
  "spaceBefore",
  "spaceAfter",
  "lineSpacing",
  "keepWithNext",
  "keepTogether",
];

function hasWordParagraphFormatting(input = {}) {
  return WORD_PARAGRAPH_FORMAT_FIELDS.some((field) => Object.prototype.hasOwnProperty.call(input, field));
}

function applyWordParagraphProperties(paragraph, input) {
  if (input.alignment) paragraph.alignment = input.alignment;
  if (typeof input.leftIndent === "number") paragraph.leftIndent = input.leftIndent;
  if (typeof input.rightIndent === "number") paragraph.rightIndent = input.rightIndent;
  if (typeof input.firstLineIndent === "number") paragraph.firstLineIndent = input.firstLineIndent;
  if (typeof input.spaceBefore === "number") paragraph.spaceBefore = input.spaceBefore;
  if (typeof input.spaceAfter === "number") paragraph.spaceAfter = input.spaceAfter;
  if (typeof input.lineSpacing === "number") paragraph.lineSpacing = input.lineSpacing;
  if (typeof input.keepWithNext === "boolean") paragraph.keepWithNext = input.keepWithNext;
  if (typeof input.keepTogether === "boolean") paragraph.keepTogether = input.keepTogether;
}

function clearWordParagraphListFormatting(paragraph, warnings = [], index = null) {
  const label = index === null ? "paragraph list" : `paragraph ${index} list`;
  const range = typeof paragraph.getRange === "function" ? paragraph.getRange() : null;
  if (paragraph.listItem && typeof paragraph.listItem.removeFromList === "function") {
    try {
      paragraph.listItem.removeFromList();
      return "listItem.removeFromList";
    } catch (error) {
      warnings.push(`${label}: ${error.message}`);
    }
  }
  if (range?.listFormat && typeof range.listFormat.removeNumbers === "function") {
    try {
      range.listFormat.removeNumbers();
      return "range.listFormat.removeNumbers";
    } catch (error) {
      warnings.push(`${label}: ${error.message}`);
    }
  }
  if (range?.listFormat && typeof range.listFormat.applyBulletDefault === "function") {
    warnings.push(`${label}: list format API present but no safe remove method found`);
  }
  return null;
}

async function applyWordParagraphFormatting(context, range, input = {}) {
  if (!hasWordParagraphFormatting(input)) return { paragraphCount: 0 };
  if (!range.paragraphs || typeof range.paragraphs.load !== "function") {
    throw new Error("Word paragraph formatting API is unavailable on the current selection. Please update Office or use a newer Word API requirement set.");
  }
  const paragraphs = range.paragraphs;
  paragraphs.load("items");
  await context.sync();
  const items = paragraphs.items || [];
  if (items.length === 0) {
    throw new Error("No paragraphs were found in the current Word selection.");
  }
  const paragraphResults = [];
  const warnings = [];
  for (let index = 0; index < items.length; index += 1) {
    const paragraph = items[index];
    const actions = [];
    try {
      if (input.clearListFormatting === true) {
        const listAction = clearWordParagraphListFormatting(paragraph, warnings, index);
        if (listAction) actions.push(listAction);
      }
      applyWordParagraphProperties(paragraph, input);
      actions.push(...WORD_PARAGRAPH_FORMAT_FIELDS.filter((field) => Object.prototype.hasOwnProperty.call(input, field)));
      paragraphResults.push({ index, ok: true, actions });
    } catch (error) {
      paragraphResults.push({ index, ok: false, error: formatOfficeError(error) });
    }
  }
  return { paragraphCount: items.length, paragraphs: paragraphResults, warnings };
}

function nonEmptyText(text) {
  return String(text || "").replace(/\s+/g, "");
}

function isLikelyHeading(text) {
  const trimmed = String(text || "").trim();
  if (!trimmed) return false;
  return /^([一二三四五六七八九十]+|[0-9]+)[、.．]/.test(trimmed)
    || /^（[一二三四五六七八九十0-9]+）/.test(trimmed)
    || /^第[一二三四五六七八九十0-9]+[章节部分]/.test(trimmed)
    || /^#{1,3}\s+/.test(trimmed);
}

function presetParagraphFormats(input = {}) {
  const preset = input.preset || "news_article";
  const fontName = input.fontName || (preset === "report_document" ? "宋体" : "宋体");
  const bodyFontSize = input.bodyFontSize || 12;
  const titleFontSize = input.titleFontSize || (preset === "report_document" ? 18 : 22);
  const subtitleFontSize = input.subtitleFontSize || 12;
  const headingFontSize = input.headingFontSize || 14;
  const bodyFirstLineIndent = typeof input.bodyFirstLineIndent === "number" ? input.bodyFirstLineIndent : 24;
  const bodyLineSpacing = input.bodyLineSpacing || 22;
  const bodySpaceAfter = typeof input.bodySpaceAfter === "number" ? input.bodySpaceAfter : 6;
  return {
    title: {
      fontName,
      fontSize: titleFontSize,
      bold: true,
      alignment: "Centered",
      firstLineIndent: 0,
      spaceBefore: 0,
      spaceAfter: 8,
      lineSpacing: Math.max(24, titleFontSize + 8),
      keepWithNext: true,
    },
    subtitle: {
      fontName,
      fontSize: subtitleFontSize,
      bold: false,
      fontColor: "#666666",
      alignment: "Centered",
      firstLineIndent: 0,
      spaceBefore: 0,
      spaceAfter: 12,
      lineSpacing: 18,
      keepWithNext: true,
    },
    lead: {
      fontName,
      fontSize: bodyFontSize,
      bold: false,
      alignment: "Justified",
      firstLineIndent: 0,
      spaceBefore: 0,
      spaceAfter: bodySpaceAfter,
      lineSpacing: bodyLineSpacing,
    },
    heading: {
      fontName,
      fontSize: headingFontSize,
      bold: true,
      alignment: "Left",
      firstLineIndent: 0,
      spaceBefore: 12,
      spaceAfter: 6,
      lineSpacing: 20,
      keepWithNext: true,
    },
    body: {
      fontName,
      fontSize: bodyFontSize,
      bold: false,
      alignment: "Justified",
      firstLineIndent: bodyFirstLineIndent,
      spaceBefore: 0,
      spaceAfter: bodySpaceAfter,
      lineSpacing: bodyLineSpacing,
    },
  };
}

function classifyPresetParagraph(text, nonEmptyIndex, input = {}) {
  const titleParagraphs = Math.max(0, Math.floor(input.titleParagraphs ?? 1));
  const subtitleParagraphs = Math.max(0, Math.floor(input.subtitleParagraphs ?? 1));
  const leadParagraphs = Math.max(0, Math.floor(input.leadParagraphs ?? 1));
  if (nonEmptyIndex < titleParagraphs) return "title";
  if (nonEmptyIndex < titleParagraphs + subtitleParagraphs) return "subtitle";
  if (input.detectHeadings !== false && isLikelyHeading(text)) return "heading";
  if (nonEmptyIndex < titleParagraphs + subtitleParagraphs + leadParagraphs) return "lead";
  return "body";
}

function applyWordParagraphPreset(paragraph, format, warnings = []) {
  trySet(paragraph, "style", format.style, warnings);
  if (format.styleBuiltIn) warnings.push("styleBuiltIn skipped in preset formatting to avoid host-specific ItemNotFound failures.");
  applyWordParagraphProperties(paragraph, format);
  const range = typeof paragraph.getRange === "function" ? paragraph.getRange() : null;
  if (range) {
    applyWordRangeFormatting(range, format);
  } else if (format.fontName || format.fontSize || format.fontColor || typeof format.bold === "boolean") {
    warnings.push("paragraph font formatting target unavailable");
  }
}

function formatOfficeError(error) {
  return error?.message || String(error);
}

function previewText(text, maxLength = 80) {
  const normalized = String(text || "").replace(/\s+/g, " ").trim();
  return normalized.length > maxLength ? `${normalized.slice(0, maxLength)}...` : normalized;
}

function safeReadWordProperty(target, property, warnings, label = property) {
  try {
    return target?.[property];
  } catch (error) {
    warnings?.push(`${label}: ${formatOfficeError(error)}`);
    return undefined;
  }
}

function getFirstWordRangeParagraph(range) {
  try {
    return range?.paragraphs?.items?.[0] || null;
  } catch {
    return null;
  }
}

async function loadWordRangeParagraphProperties(context, ranges = [], warnings = []) {
  const paragraphs = [];
  for (const item of ranges) {
    const range = item?.range || item;
    try {
      const collection = range?.paragraphs;
      if (!collection || typeof collection.load !== "function") {
        warnings.push(`${item?.label || "range"}.paragraphs: unavailable`);
        continue;
      }
      collection.load("items");
      paragraphs.push({ label: item?.label || "range", collection });
    } catch (error) {
      warnings.push(`${item?.label || "range"}.paragraphs.load: ${formatOfficeError(error)}`);
    }
  }
  if (!paragraphs.length) return paragraphs;
  try {
    await context.sync();
  } catch (error) {
    warnings.push(`Word paragraph collection sync: ${formatOfficeError(error)}`);
    return paragraphs;
  }
  const properties = [];
  for (const item of paragraphs) {
    for (const paragraph of item.collection.items || []) {
      try {
        paragraph.load(["alignment", "leftIndent", "rightIndent", "firstLineIndent", "spaceBefore", "spaceAfter", "lineSpacing"]);
        properties.push({ label: item.label, paragraph });
      } catch (error) {
        warnings.push(`${item.label}.paragraph.load: ${formatOfficeError(error)}`);
      }
    }
  }
  if (properties.length) {
    try {
      await context.sync();
    } catch (error) {
      warnings.push(`Word paragraph property sync: ${formatOfficeError(error)}`);
    }
  }
  return paragraphs;
}

// Output keys of a paragraph structure, grouped by the host property family they need.
const WORD_PARAGRAPH_FIELD_GROUPS = {
  style: ["style", "styleBuiltIn"],
  font: ["fontName", "fontSize", "bold", "fontColor"],
  paragraph: [
    "alignment",
    "firstLineIndent",
    "leftIndent",
    "rightIndent",
    "spaceBefore",
    "spaceAfter",
    "lineSpacing",
    "keepWithNext",
    "keepTogether",
  ],
};

const WORD_PARAGRAPH_FULL_PLAN = Object.freeze({ style: true, font: true, paragraph: true });

// `fields` gates loading, not only output trimming: a text-only read must not pull style/font/
// paragraph properties from the host. A field matches a group when it is one of that group's
// output keys or a dotted path under the group name (font.size / paragraph.* / font.*).
function resolveWordParagraphFieldPlan(fields) {
  const tokens = Array.isArray(fields) && fields.length
    ? fields.map((field) => String(field ?? "").trim().toLowerCase()).filter(Boolean)
    : null;
  if (!tokens) return { ...WORD_PARAGRAPH_FULL_PLAN };
  const wants = (group) => {
    const keys = WORD_PARAGRAPH_FIELD_GROUPS[group];
    const prefix = `${group}.`;
    return tokens.some((token) => keys.includes(token) || token.startsWith(prefix));
  };
  return { style: wants("style"), font: wants("font"), paragraph: wants("paragraph") };
}

function safeLoadWordParagraphFormatting(paragraph, index, warnings, plan = WORD_PARAGRAPH_FULL_PLAN) {
  const needs = plan || WORD_PARAGRAPH_FULL_PLAN;
  const properties = ["text"];
  if (needs.style) properties.push("style", "styleBuiltIn");
  if (needs.paragraph) {
    properties.push(
      "alignment",
      "leftIndent",
      "rightIndent",
      "firstLineIndent",
      "spaceBefore",
      "spaceAfter",
      "lineSpacing",
      "keepWithNext",
      "keepTogether",
    );
  }
  try {
    paragraph.load(properties);
  } catch (error) {
    warnings.push(`paragraph ${index} load paragraph properties: ${formatOfficeError(error)}`);
    paragraph.load("text");
  }
  if (!needs.font) return null;
  const range = typeof paragraph.getRange === "function" ? paragraph.getRange() : null;
  if (range) {
    try {
      range.font.load(["name", "size", "bold", "color"]);
    } catch (error) {
      warnings.push(`paragraph ${index} load font properties: ${formatOfficeError(error)}`);
    }
  }
  return range;
}

function classifyParagraphRole(text, nonEmptyIndex, options = {}) {
  if (!nonEmptyText(text)) return "blank";
  return classifyPresetParagraph(text, nonEmptyIndex, options);
}

function paragraphStructure(paragraph, range, index, role, input, warnings = [], plan = WORD_PARAGRAPH_FULL_PLAN) {
  const needs = plan || WORD_PARAGRAPH_FULL_PLAN;
  const text = safeReadWordProperty(paragraph, "text", warnings, `paragraph ${index}.text`) || "";
  const item = {
    index,
    previewText: previewText(text, input.maxTextLength || 120),
    role,
  };
  if (needs.style) {
    item.style = safeReadWordProperty(paragraph, "style", warnings, `paragraph ${index}.style`);
    item.styleBuiltIn = safeReadWordProperty(paragraph, "styleBuiltIn", warnings, `paragraph ${index}.styleBuiltIn`);
  }
  if (needs.font) {
    item.fontName = safeReadWordProperty(range?.font, "name", warnings, `paragraph ${index}.font.name`);
    item.fontSize = safeReadWordProperty(range?.font, "size", warnings, `paragraph ${index}.font.size`);
    item.bold = safeReadWordProperty(range?.font, "bold", warnings, `paragraph ${index}.font.bold`);
    item.fontColor = safeReadWordProperty(range?.font, "color", warnings, `paragraph ${index}.font.color`);
  }
  if (needs.paragraph) {
    item.alignment = safeReadWordProperty(paragraph, "alignment", warnings, `paragraph ${index}.alignment`);
    item.firstLineIndent = safeReadWordProperty(paragraph, "firstLineIndent", warnings, `paragraph ${index}.firstLineIndent`);
    item.leftIndent = safeReadWordProperty(paragraph, "leftIndent", warnings, `paragraph ${index}.leftIndent`);
    item.rightIndent = safeReadWordProperty(paragraph, "rightIndent", warnings, `paragraph ${index}.rightIndent`);
    item.spaceBefore = safeReadWordProperty(paragraph, "spaceBefore", warnings, `paragraph ${index}.spaceBefore`);
    item.spaceAfter = safeReadWordProperty(paragraph, "spaceAfter", warnings, `paragraph ${index}.spaceAfter`);
    item.lineSpacing = safeReadWordProperty(paragraph, "lineSpacing", warnings, `paragraph ${index}.lineSpacing`);
    item.keepWithNext = safeReadWordProperty(paragraph, "keepWithNext", warnings, `paragraph ${index}.keepWithNext`);
    item.keepTogether = safeReadWordProperty(paragraph, "keepTogether", warnings, `paragraph ${index}.keepTogether`);
  }
  if (input.includeText) item.text = text;
  return item;
}

function buildWordParagraphStructure(entry, paragraph, range, input, warnings, mode, plan = WORD_PARAGRAPH_FULL_PLAN) {
  if (mode === "full") return paragraphStructure(paragraph, range, entry.index, entry.role, input, warnings, plan);
  const item = {
    index: entry.index,
    previewText: previewText(entry.text, input.maxTextLength || 120),
    role: entry.role,
  };
  if (mode === "structure" && (plan || WORD_PARAGRAPH_FULL_PLAN).style) {
    item.style = safeReadWordProperty(paragraph, "style", warnings, `paragraph ${entry.index}.style`);
    item.styleBuiltIn = safeReadWordProperty(paragraph, "styleBuiltIn", warnings, `paragraph ${entry.index}.styleBuiltIn`);
  }
  if (input.includeText) item.text = entry.text;
  return item;
}

async function loadWordParagraphStructures(context, input = {}) {
  const target = input.target || "Document";
  const range = target === "Selection" ? context.document.getSelection() : context.document.body;
  if (!range.paragraphs || typeof range.paragraphs.load !== "function") {
    throw new Error("Word paragraph collection API is unavailable for the selected target.");
  }
  const paragraphs = range.paragraphs;
  const warnings = [];
  let items = [];
  try {
    paragraphs.load("items/text");
    await context.sync();
    items = paragraphs.items || [];
  } catch (bulkError) {
    // Some hosts/mocks only allow loading the item collection, then each paragraph's text.
    paragraphs.load("items");
    await context.sync();
    items = paragraphs.items || [];
    for (let index = 0; index < items.length; index += 1) {
      try { items[index].load("text"); }
      catch (error) { warnings.push(`paragraph ${index} load text: ${formatOfficeError(error)}`); }
    }
    await context.sync();
  }
  const mode = ["text", "structure", "full"].includes(input.mode) ? input.mode : "full";
  const total = items.length;
  const startIndex = input.startIndex !== undefined ? Math.max(0, Math.min(total, Math.floor(Number(input.startIndex)))) : 0;
  const endIndex = input.endIndex !== undefined ? Math.max(startIndex - 1, Math.min(total - 1, Math.floor(Number(input.endIndex)))) : total - 1;
  let nonEmptyIndex = 0;
  const base = [];
  for (let index = 0; index < total; index += 1) {
    const text = items[index].text || "";
    const role = classifyParagraphRole(text, nonEmptyIndex, input);
    if (role !== "blank") nonEmptyIndex += 1;
    base.push({ index, text, role });
  }
  const selected = [];
  for (let index = startIndex; index <= endIndex; index += 1) selected.push(base[index]);
  const ranges = new Array(total).fill(null);
  // `fields` gates the load stage: only the property families this read actually asks for are
  // pulled from the host. A text-only read must not load style/font/paragraph properties.
  const plan = resolveWordParagraphFieldPlan(input.fields);
  if (mode === "structure" && selected.length && plan.style) {
    for (const entry of selected) {
      try { items[entry.index].load(["style", "styleBuiltIn"]); }
      catch (error) { warnings.push(`paragraph ${entry.index} load style: ${formatOfficeError(error)}`); }
    }
    await context.sync();
  } else if (mode === "full" && selected.length) {
    for (const entry of selected) ranges[entry.index] = safeLoadWordParagraphFormatting(items[entry.index], entry.index, warnings, plan);
    await context.sync();
  }
  const structures = selected.map((entry) => buildWordParagraphStructure(entry, items[entry.index], ranges[entry.index], input, warnings, mode, plan));
  const truncated = endIndex < total - 1;
  return {
    items, ranges, structures, warnings, mode, totalCount: total, base,
    startIndex, endIndex, truncated,
    nextStartIndex: truncated ? endIndex + 1 : null,
  };
}

async function wordReadDocumentStructure(input) {
  input = input || {};
  const mode = ["text", "structure", "full"].includes(input.mode) ? input.mode : "full";
  const fields = Array.isArray(input.fields) && input.fields.length ? input.fields : null;
  return Word.run(async (context) => {
    const result = await loadWordParagraphStructures(context, {
      preset: "news_article",
      detectHeadings: true,
      ...input,
      mode,
    });
    const paragraphs = fields
      ? result.structures.map((item) => Object.fromEntries(fields.filter((field) => field in item).map((field) => [field, item[field]])))
      : result.structures;
    return {
      host: "Word",
      target: input.target || "Document",
      mode,
      paragraphCount: result.totalCount,
      returnedCount: paragraphs.length,
      startIndex: result.startIndex,
      endIndex: result.endIndex,
      truncated: result.truncated,
      nextStartIndex: result.nextStartIndex,
      paragraphs,
      warnings: result.warnings,
    };
  });
}

async function wordApplyDocumentPreset(input) {
  return Word.run(async (context) => {
    const options = { preset: "news_article", ...(input || {}) };
    const { items: paragraphs, structures: beforeStructures, warnings } = await loadWordParagraphStructures(context, {
      ...options,
      includeText: true,
      detectHeadings: options.detectHeadings !== false,
    });
    const formats = presetParagraphFormats(options);
    const counts = { title: 0, subtitle: 0, lead: 0, heading: 0, body: 0, blank: 0 };
    let nonEmptyIndex = 0;
    const paragraphResults = [];
    for (let index = 0; index < paragraphs.length; index += 1) {
      const paragraph = paragraphs[index];
      const before = beforeStructures[index] || { index, previewText: previewText(paragraph.text) };
      if (!nonEmptyText(paragraph.text)) {
        counts.blank += 1;
        paragraphResults.push({
          index,
          role: "blank",
          previewText: before.previewText,
          actions: [],
          ok: true,
          skipped: true,
          reason: "blank paragraph",
        });
        continue;
      }
      const kind = classifyPresetParagraph(paragraph.text, nonEmptyIndex, options);
      const actions = [];
      try {
        if (options.clearListFormatting === true) {
          const listAction = clearWordParagraphListFormatting(paragraph, warnings, index);
          actions.push("clearListFormatting");
          if (listAction) actions.push(listAction);
        }
        applyWordParagraphPreset(paragraph, formats[kind], warnings);
        actions.push("font", "paragraph", "spacing", "lineSpacing");
        if (kind === "title" || kind === "subtitle") actions.push("center");
        if (kind === "heading") actions.push("headingStyleWithoutList");
        paragraphResults.push({
          index,
          role: kind,
          previewText: before.previewText,
          actions,
          ok: true,
        });
      } catch (error) {
        const message = formatOfficeError(error);
        warnings.push(`paragraph ${index}: ${message}`);
        paragraphResults.push({
          index,
          role: kind,
          previewText: before.previewText,
          actions,
          ok: false,
          error: message,
        });
      }
      counts[kind] += 1;
      nonEmptyIndex += 1;
    }
    await context.sync();
    return {
      host: "Word",
      presetApplied: true,
      preset: options.preset,
      target: options.target || "Document",
      paragraphCount: paragraphs.length,
      formattedParagraphCount: nonEmptyIndex,
      counts,
      paragraphs: paragraphResults,
      skippedParagraphs: paragraphResults.filter((item) => item.skipped),
      warnings,
    };
  });
}

async function wordFormatNewsArticle(input) {
  return wordApplyDocumentPreset({ preset: "news_article", ...(input || {}) });
}

function buildParagraphTargetIndexes(structures, input = {}) {
  const selected = new Set();
  const explicitIndexes = Array.isArray(input.indexes)
    ? input.indexes.map((value) => Number(value)).filter((value) => Number.isInteger(value) && value >= 0)
    : [];
  for (const index of explicitIndexes) selected.add(index);

  const containsText = String(input.containsText || "").trim();
  const headingText = String(input.headingText || "").trim();
  // Neighbour paragraphs are addressed by absolute index, so the upper bound must be the
  // document total — never the current window length, which would truncate neighbours when
  // the caller passed startIndex/endIndex.
  const requestedTotal = Number(input.totalCount);
  const totalCount = Number.isInteger(requestedTotal) && requestedTotal > 0
    ? Math.max(requestedTotal, structures.length)
    : structures.length;
  for (const item of structures) {
    const text = item.text || "";
    if (input.role && item.role === input.role) selected.add(item.index);
    if (input.style && item.style === input.style) selected.add(item.index);
    if (input.styleBuiltIn && item.styleBuiltIn === input.styleBuiltIn) selected.add(item.index);
    if (containsText && text.includes(containsText)) selected.add(item.index);
    if (headingText && (item.role === "heading" || item.role === "title") && text.includes(headingText)) {
      selected.add(item.index);
      const count = Math.max(0, Math.floor(input.includeFollowingParagraphs || 0));
      for (let offset = 1; offset <= count; offset += 1) {
        const nextIndex = item.index + offset;
        if (nextIndex < totalCount) selected.add(nextIndex);
      }
    }
  }
  return [...selected].sort((a, b) => a - b);
}

function applyWordParagraphEdit(paragraph, range, input = {}, warnings = [], index = 0) {
  const actions = [];
  const ensureNewParagraph = input.ensureNewParagraph !== false;
  const normalizeParagraphText = (text, before = false) => {
    if (!ensureNewParagraph) return text;
    const value = String(text || "");
    if (!value) return value;
    if (before) return value.endsWith("\n") || value.endsWith("\r") ? value : `${value}\n`;
    return value.startsWith("\n") || value.startsWith("\r") ? value : `\n${value}`;
  };
  if (typeof input.replaceText === "string") {
    if (!range || typeof range.insertText !== "function") {
      throw new Error("replaceText requires a paragraph range with insertText support.");
    }
    range.insertText(input.replaceText, Word.InsertLocation.replace);
    actions.push("replaceText");
  }
  if (typeof input.insertBefore === "string") {
    if (!range || typeof range.insertText !== "function") {
      throw new Error("insertBefore requires a paragraph range with insertText support.");
    }
    range.insertText(normalizeParagraphText(input.insertBefore, true), Word.InsertLocation.before);
    actions.push("insertBefore");
  }
  if (typeof input.insertAfter === "string") {
    if (!range || typeof range.insertText !== "function") {
      throw new Error("insertAfter requires a paragraph range with insertText support.");
    }
    range.insertText(normalizeParagraphText(input.insertAfter, false), Word.InsertLocation.after);
    actions.push("insertAfter");
  }
  if (typeof input.insertAfterParagraph === "string") {
    if (!range || typeof range.insertText !== "function") {
      throw new Error("insertAfterParagraph requires a paragraph range with insertText support.");
    }
    range.insertText(normalizeParagraphText(input.insertAfterParagraph, false), Word.InsertLocation.after);
    actions.push("insertAfterParagraph");
  }
  const format = input.format || {};
  if (Object.keys(format).length > 0) {
    if (input.clearListFormatting === true || format.clearListFormatting === true) {
      const listAction = clearWordParagraphListFormatting(paragraph, warnings, index);
      actions.push("clearListFormatting");
      if (listAction) actions.push(listAction);
    }
    applyWordParagraphProperties(paragraph, format);
    if (range) applyWordRangeFormatting(range, format);
    actions.push(...Object.keys(format));
  }
  return actions;
}

async function wordFormatParagraphs(input) {
  return Word.run(async (context) => {
    const options = { target: "Document", includeText: true, detectHeadings: true, ...(input || {}) };
    // First read only text/roles, then load paragraph formatting for the targets that will actually be edited.
    const { items, structures, warnings, totalCount } = await loadWordParagraphStructures(context, { ...options, mode: "text" });
    const targetIndexes = buildParagraphTargetIndexes(structures, { ...options, totalCount });
    // structures is the returned window, so look entries up by absolute index.
    const structureByIndex = new Map(structures.map((item) => [item.index, item]));
    const structureAt = (index) => structureByIndex.get(index);
    const ranges = new Array(items.length).fill(null);
    for (const index of targetIndexes) {
      if (!items[index]) continue;
      ranges[index] = safeLoadWordParagraphFormatting(items[index], index, warnings);
    }
    if (targetIndexes.length) await context.sync();
    const results = [];
    for (const index of targetIndexes) {
      const paragraph = items[index];
      if (!paragraph) {
        results.push({ index, ok: false, error: "paragraph index out of range", actions: [] });
        continue;
      }
      try {
        const actions = applyWordParagraphEdit(paragraph, ranges[index], options, warnings, index);
        results.push({
          index,
          role: structureAt(index)?.role,
          previewText: structureAt(index)?.previewText,
          actions,
          ok: true,
        });
      } catch (error) {
        results.push({
          index,
          role: structureAt(index)?.role,
          previewText: structureAt(index)?.previewText,
          actions: [],
          ok: false,
          error: formatOfficeError(error),
        });
      }
    }
    await context.sync();
    return {
      host: "Word",
      target: options.target,
      matchedParagraphCount: targetIndexes.length,
      formattedParagraphCount: results.filter((item) => item.ok).length,
      paragraphs: results,
      warnings,
    };
  });
}

function trySet(target, property, value, warnings, label = property) {
  if (value === undefined || value === null) return;
  if (!target) {
    warnings.push(`${label}: target unavailable`);
    return;
  }
  try {
    target[property] = value;
  } catch (error) {
    warnings.push(`${label}: ${error.message}`);
  }
}

function tryCall(target, method, args, warnings, label = method) {
  if (!target || typeof target[method] !== "function") {
    warnings.push(`${label}: method unavailable`);
    return undefined;
  }
  try {
    return target[method](...(args || []));
  } catch (error) {
    warnings.push(`${label}: ${error.message}`);
    return undefined;
  }
}

function makeTableCapabilityTracker() {
  return {
    applied: [],
    unsupported: [],
    attemptedButUnverified: [],
    borderRequest: null,
    borderAttempt: null,
  };
}

function recordTableCapability(tracker, status, label) {
  if (!tracker || !label) return;
  const key = status === "unsupported" ? "unsupported" : status === "attemptedButUnverified" ? "attemptedButUnverified" : "applied";
  if (!tracker[key].includes(label)) tracker[key].push(label);
}

function trySetTracked(target, property, value, warnings, tracker, label = property, status = "applied") {
  if (value === undefined || value === null) return false;
  if (!target) {
    warnings.push(`${label}: target unavailable`);
    recordTableCapability(tracker, "unsupported", label);
    return false;
  }
  try {
    target[property] = value;
    recordTableCapability(tracker, status, label);
    return true;
  } catch (error) {
    warnings.push(`${label}: ${formatOfficeError(error)}`);
    recordTableCapability(tracker, "unsupported", label);
    return false;
  }
}

function normalizeWordTableValues(rowCount, columnCount, values) {
  const rows = [];
  const source = Array.isArray(values) ? values : [];
  for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
    const row = [];
    const sourceRow = Array.isArray(source[rowIndex]) ? source[rowIndex] : [];
    for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
      row.push(sourceRow[columnIndex] ?? "");
    }
    rows.push(row);
  }
  return rows;
}

function getTableRows(table, warnings = [], label = "table") {
  try {
    const rows = table?.rows;
    if (rows?.load && typeof rows.load === "function") rows.load("items");
    return rows;
  } catch (error) {
    warnings.push(`${label}.rows: ${formatOfficeError(error)}`);
    return null;
  }
}

function getTableRow(table, rowIndex, warnings = [], label = "table") {
  try {
    if (table?.rows?.getItemAt) return table.rows.getItemAt(rowIndex);
    if (table?.rows?.items) return table.rows.items[rowIndex] || null;
  } catch (error) {
    warnings.push(`${label}.rows[${rowIndex}]: ${formatOfficeError(error)}`);
  }
  return null;
}

function getTableRowRange(table, rowIndex, warnings = [], label = "table") {
  const row = getTableRow(table, rowIndex, warnings, label);
  try {
    if (row?.getRange) return row.getRange();
    if (row?.range) return row.range;
  } catch (error) {
    warnings.push(`${label}.rowRange[${rowIndex}]: ${formatOfficeError(error)}`);
  }
  return null;
}

function getWordTableCell(table, rowIndex, columnIndex, warnings = [], label = "cell") {
  try {
    if (typeof table?.getCell === "function") return table.getCell(rowIndex, columnIndex);
  } catch (error) {
    warnings.push(`${label}.getCell(${rowIndex},${columnIndex}): ${formatOfficeError(error)}`);
  }
  try {
    const row = getTableRow(table, rowIndex, warnings, label);
    if (row?.cells?.getItemAt) return row.cells.getItemAt(columnIndex);
    if (row?.cells?.items) return row.cells.items[columnIndex] || null;
  } catch (error) {
    warnings.push(`${label}.cells[${columnIndex}]: ${formatOfficeError(error)}`);
  }
  return null;
}

function getWordTableCellRange(cell, warnings = [], label = "cell") {
  try {
    if (cell?.body?.getRange) return cell.body.getRange();
    if (cell?.getRange) return cell.getRange();
    if (cell?.range) return cell.range;
  } catch (error) {
    warnings.push(`${label}.range: ${formatOfficeError(error)}`);
  }
  return null;
}

function getWordTableCellRanges(table, rowIndex, columnCount, warnings = [], label = "row") {
  const ranges = [];
  const cells = [];
  for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
    const cell = getWordTableCell(table, rowIndex, columnIndex, warnings, `${label}.cell ${columnIndex}`);
    const range = getWordTableCellRange(cell, warnings, `${label}.cell ${columnIndex}`);
    if (cell || range) cells.push({ cell, range, columnIndex });
    if (range) ranges.push({ range, cell, columnIndex });
  }
  return { ranges, cells };
}

function setRangeFont(range, input = {}, warnings = [], label = "range", tracker = null) {
  if (!range?.font) {
    warnings.push(`${label}.font: target unavailable`);
    if (input.fontName !== undefined) recordTableCapability(tracker, "unsupported", `${label}.fontName`);
    if (input.fontSize !== undefined) recordTableCapability(tracker, "unsupported", `${label}.fontSize`);
    if (input.fontColor !== undefined) recordTableCapability(tracker, "unsupported", `${label}.fontColor`);
    if (input.bold !== undefined) recordTableCapability(tracker, "unsupported", `${label}.bold`);
    return;
  }
  trySetTracked(range.font, "name", input.fontName, warnings, tracker, `${label}.fontName`);
  trySetTracked(range.font, "size", input.fontSize, warnings, tracker, `${label}.fontSize`);
  trySetTracked(range.font, "color", input.fontColor, warnings, tracker, `${label}.fontColor`);
  trySetTracked(range.font, "bold", input.bold, warnings, tracker, `${label}.bold`);
}

function queueWordParagraphAlignment(range, value, requests, warnings = [], tracker = null, label = "paragraph.alignment") {
  if (value === undefined || value === null) return;
  const paragraphs = range?.paragraphs;
  if (!paragraphs || typeof paragraphs.load !== "function") {
    warnings.push(`${label}: Word.Paragraph collection unavailable`);
    recordTableCapability(tracker, "unsupported", label);
    return;
  }
  try {
    paragraphs.load("items");
    requests.push({ paragraphs, value, label });
  } catch (error) {
    warnings.push(`${label}: ${formatOfficeError(error)}`);
    recordTableCapability(tracker, "unsupported", label);
  }
}

function applyWordTableRowFormatting(table, rowIndex, input = {}, warnings = [], label = "row", tracker = makeTableCapabilityTracker()) {
  const range = getTableRowRange(table, rowIndex, warnings, label);
  const columnCount = Math.max(0, Number(input.columnCount || safeReadWordProperty(table, "columnCount", [], `${label}.columnCount`) || 0));
  const ranges = [];
  const cells = [];
  if (range) {
    ranges.push({ range, cell: null, columnIndex: null });
  } else if (columnCount > 0) {
    const cellResult = getWordTableCellRanges(table, rowIndex, columnCount, warnings, label);
    ranges.push(...cellResult.ranges);
    cells.push(...cellResult.cells);
  }
  if (!ranges.length && !cells.length) {
    warnings.push(`${label}: row range unavailable`);
    for (const key of ["fontName", "fontSize", "fontColor", "bold", "horizontalAlignment", "alignment", "verticalAlignment", "shadingColor"]) {
      if (input[key] !== undefined && input[key] !== null) recordTableCapability(tracker, "unsupported", `${label}.${key}`);
    }
    return tracker;
  }
  for (const item of ranges) {
    setRangeFont(item.range, {
      fontName: input.fontName,
      fontSize: input.fontSize,
      fontColor: input.fontColor,
      bold: input.bold,
    }, warnings, label, tracker);
    trySetTracked(item.range, "alignment", input.horizontalAlignment || input.alignment, warnings, tracker, `${label}.horizontalAlignment`);
    trySetTracked(item.range, "verticalAlignment", input.verticalAlignment, warnings, tracker, `${label}.verticalAlignment`);
    trySetTracked(item.range, "shadingColor", input.shadingColor, warnings, tracker, `${label}.shadingColor`);
  }
  for (const item of cells) {
    trySetTracked(item.cell, "verticalAlignment", input.verticalAlignment, warnings, tracker, `${label}.cell ${item.columnIndex}.verticalAlignment`);
    trySetTracked(item.cell, "shadingColor", input.shadingColor, warnings, tracker, `${label}.cell ${item.columnIndex}.shadingColor`);
  }
  return tracker;
}

function applyWordTableFormatting(table, input, warnings = [], capability = makeTableCapabilityTracker()) {
  if (!table) {
    warnings.push("table: target unavailable");
    recordTableCapability(capability, "unsupported", "table");
    return capability;
  }
  trySetTracked(table, "style", input.style, warnings, capability, "style");
  trySetTracked(table, "styleBuiltIn", input.styleBuiltIn, warnings, capability, "styleBuiltIn");
  trySetTracked(table, "headerRowCount", input.headerRowCount, warnings, capability, "headerRowCount");
  trySetTracked(table, "alignment", input.alignment || input.horizontalAlignment, warnings, capability, "alignment");
  trySetTracked(table, "shadingColor", input.shadingColor, warnings, capability, "shadingColor");
  trySetTracked(table, "width", input.width, warnings, capability, "width");
  trySetTracked(table, "styleBandedRows", input.styleBandedRows, warnings, capability, "styleBandedRows");
  trySetTracked(table, "styleBandedColumns", input.styleBandedColumns, warnings, capability, "styleBandedColumns");
  trySetTracked(table, "styleFirstColumn", input.styleFirstColumn, warnings, capability, "styleFirstColumn");
  trySetTracked(table, "styleLastColumn", input.styleLastColumn, warnings, capability, "styleLastColumn");
  trySetTracked(table, "styleTotalRow", input.styleTotalRow, warnings, capability, "styleTotalRow");
  const repeatHeaderRows = input.repeatHeaderRows ?? input.headerRowRepeatOnNewPage;
  if (typeof repeatHeaderRows === "boolean") {
    trySetTracked(table, "repeatHeaderRows", repeatHeaderRows, warnings, capability, "repeatHeaderRows", "attemptedButUnverified");
    const row = getTableRow(table, 0, warnings, "headerRow");
    trySetTracked(row, "isHeader", repeatHeaderRows, warnings, capability, "headerRow.isHeader", "attemptedButUnverified");
    trySetTracked(row, "repeatHeader", repeatHeaderRows, warnings, capability, "headerRow.repeatHeader", "attemptedButUnverified");
  }
  if (input.autoFit) tryCall(table, "autoFitWindow", [], warnings, "autoFitWindow");
  if (input.distributeColumns) tryCall(table, "distributeColumns", [], warnings);
  if (input.cellPadding) {
    tryCall(table, "setCellPadding", [
      input.cellPadding.top ?? 0,
      input.cellPadding.right ?? 0,
      input.cellPadding.bottom ?? 0,
      input.cellPadding.left ?? 0,
    ], warnings, "setCellPadding");
  }
  if (input.borderColor || input.borderType || typeof input.borderWidth === "number") {
    applyWordTableBordersOoxml(table, input, warnings, capability);
  }
  if (input.verticalAlignment) trySetTracked(table, "verticalAlignment", input.verticalAlignment, warnings, capability, "verticalAlignment");
  if (input.fontName || typeof input.fontSize === "number" || input.fontColor || typeof input.bold === "boolean") {
    try {
      const range = typeof table.getRange === "function" ? table.getRange() : null;
      if (range?.font) {
        setRangeFont(range, input, warnings, "table", capability);
      } else {
        warnings.push("table font range unavailable; table-wide font formatting was skipped");
        recordTableCapability(capability, "unsupported", "table.font");
      }
    } catch (error) {
      warnings.push(`table font formatting: ${formatOfficeError(error)}`);
      recordTableCapability(capability, "unsupported", "table.font");
    }
  }
  const headerRowInput = {
    fontName: input.headerRowFontName,
    fontSize: input.headerRowFontSize,
    fontColor: input.headerRowFontColor,
    bold: input.headerRowBold,
    horizontalAlignment: input.headerRowHorizontalAlignment || input.headerRowAlignment,
    verticalAlignment: input.headerRowVerticalAlignment,
    shadingColor: input.headerRowShadingColor,
  };
  if (Object.values(headerRowInput).some((value) => value !== undefined && value !== null)) {
    headerRowInput.columnCount = input.columnCount;
    applyWordTableRowFormatting(table, 0, headerRowInput, warnings, "headerRow", capability);
  }
  const bodyInput = {
    fontName: input.bodyFontName,
    fontSize: input.bodyFontSize,
    fontColor: input.bodyFontColor,
    bold: input.bodyBold,
    horizontalAlignment: input.bodyHorizontalAlignment,
    verticalAlignment: input.bodyVerticalAlignment,
  };
  if (Object.values(bodyInput).some((value) => value !== undefined && value !== null)) {
    const rowCount = Number(input.rowCount || safeReadWordProperty(table, "rowCount", warnings, "table.rowCount") || 0);
    for (let rowIndex = 1; rowIndex < rowCount; rowIndex += 1) {
      bodyInput.columnCount = input.columnCount;
      applyWordTableRowFormatting(table, rowIndex, bodyInput, warnings, `bodyRow ${rowIndex}`, capability);
    }
  }
  if (Array.isArray(input.columnWidths) && input.columnWidths.length) {
    warnings.push("columnWidths replay is host-dependent and not uniformly supported by Word Office.js; width/style were applied where possible");
    recordTableCapability(capability, "attemptedButUnverified", "columnWidths");
  }
  if (Array.isArray(input.rowHeights) && input.rowHeights.length) {
    warnings.push("rowHeights replay is host-dependent and not uniformly supported by Word Office.js; style was applied where possible");
    recordTableCapability(capability, "attemptedButUnverified", "rowHeights");
  }
  return capability;
}

function wordTableSettingsCellSignature(cell = {}) {
  const copy = { ...(cell || {}) };
  delete copy.row;
  delete copy.column;
  delete copy.col;
  return JSON.stringify(copy);
}

function wordTableSettingsCellSegments(cells = []) {
  const byRow = new Map();
  for (const cell of cells) {
    const row = Number(cell.row);
    const column = Number(cell.column ?? cell.col);
    if (!Number.isInteger(row) || !Number.isInteger(column)) continue;
    if (!byRow.has(row)) byRow.set(row, []);
    byRow.get(row).push({ ...cell, row, column });
  }
  const segments = [];
  for (const [row, rowCells] of byRow.entries()) {
    rowCells.sort((left, right) => left.column - right.column);
    let current = null;
    for (const cell of rowCells) {
      if (!current || cell.column !== current.endColumn + 1) {
        current = { row, startColumn: cell.column, endColumn: cell.column, cells: [cell], format: cell };
        segments.push(current);
      } else {
        current.endColumn = cell.column;
        current.cells.push(cell);
      }
    }
  }
  return segments;
}

function wordTableSettingsComparable(value, field = "") {
  if (value === undefined || value === null) return value;
  if (/alignment/i.test(field)) {
    const text = String(value).trim().toLowerCase().replace(/[\s_-]+/g, "");
    if (text.includes("center") || text.includes("centre")) return "center";
    if (text.includes("right")) return "right";
    if (text.includes("justify")) return "justify";
    if (text.includes("left")) return "left";
    return text;
  }
  if (/heightRule/i.test(field)) {
    const text = String(value).trim().toLowerCase().replace(/[\s_-]+/g, "");
    if (["1", "atleast", "minimum", "min"].includes(text)) return "atleast";
    if (["2", "exactly", "exact"].includes(text)) return "exactly";
    if (["0", "auto", "automatic"].includes(text)) return "auto";
    return text;
  }
  if (/autoFit/i.test(field)) {
    if (typeof value === "boolean") return value ? "window" : "fixed";
    const text = String(value).trim().toLowerCase().replace(/[\s_-]+/g, "");
    if (["2", "window", "autofitwindow", "autofitbehaviorwindow", "wdautofitwindow"].includes(text)) return "window";
    if (["0", "1", "fixed", "fixedcolumnwidth", "autofitcontent"].includes(text)) return "fixed";
    return text;
  }
  if (typeof value === "boolean") return value;
  const numeric = Number(value);
  return Number.isFinite(numeric) && String(value).trim() !== "" ? numeric : String(value).trim().toLowerCase();
}

function wordRowHeightRuleValue(value) {
  const text = String(value ?? "").trim().toLowerCase().replace(/[\s_-]+/g, "");
  const enumValues = typeof Word !== "undefined" ? (Word.RowHeightRule || {}) : {};
  if (value === 1 || ["1", "atleast", "minimum", "min"].includes(text)) return enumValues.atLeast ?? enumValues.AtLeast ?? "AtLeast";
  if (value === 2 || ["2", "exactly", "exact"].includes(text)) return enumValues.exactly ?? enumValues.Exactly ?? "Exactly";
  if (value === 0 || ["0", "auto", "automatic"].includes(text)) return enumValues.auto ?? enumValues.Auto ?? "Auto";
  return value;
}

function wordTableCellVerticalAlignmentValue(value) {
  const text = String(value ?? "").trim().toLowerCase().replace(/[\s_-]+/g, "");
  const enumValues = typeof Word !== "undefined" ? (Word.VerticalAlignment || {}) : {};
  if (["center", "middle"].includes(text)) return enumValues.center ?? enumValues.Center ?? "Center";
  if (text === "top") return enumValues.top ?? enumValues.Top ?? "Top";
  if (text === "bottom") return enumValues.bottom ?? enumValues.Bottom ?? "Bottom";
  return value;
}

async function readWordTableSettingsCells(context, table, cells = [], warnings = []) {
  const requests = [];
  for (const item of cells) {
    const row = Math.max(1, Number(item.row) || 1) - 1;
    const column = Math.max(1, Number(item.column ?? item.col) || 1) - 1;
    const cell = getWordTableCell(table, row, column, warnings, `settings cell ${row},${column}`);
    const range = getWordTableCellRange(cell, warnings, `settings cell ${row},${column}`);
    if (!range) continue;
    try {
      // Paragraph alignment is exposed by Word.Paragraph. Word.Range does not
      // consistently accept an alignment load across requirement sets.
      range.load(["text"]);
      range.font?.load?.(["name", "size", "bold"]);
      cell?.load?.(["verticalAlignment"]);
      const paragraphs = range.paragraphs;
      if (paragraphs?.load) {
        paragraphs.load("items");
        requests.push({ row: row + 1, column: column + 1, range, cell, paragraphs });
      } else {
        warnings.push(`settings cell ${row + 1},${column + 1}.paragraphs: unavailable`);
        requests.push({ row: row + 1, column: column + 1, range, cell, paragraphs: null });
      }
    } catch (error) {
      warnings.push(`settings cell ${row + 1},${column + 1}.load: ${formatOfficeError(error)}`);
    }
  }
  if (requests.length) {
    try { await context.sync(); } catch (error) { warnings.push(`settings cell readback sync: ${formatOfficeError(error)}`); }
  }
  const paragraphItems = [];
  for (const item of requests) {
    for (const paragraph of item.paragraphs?.items || []) {
      try {
        paragraph.load(["alignment"]);
        paragraphItems.push(paragraph);
      } catch (error) {
        warnings.push(`settings cell ${item.row},${item.column}.paragraph.load: ${formatOfficeError(error)}`);
      }
    }
  }
  if (paragraphItems.length) {
    try { await context.sync(); } catch (error) { warnings.push(`settings cell paragraph readback sync: ${formatOfficeError(error)}`); }
  }
  return requests.map((item) => ({
    row: item.row,
    column: item.column,
    format: {
      font: {
        name: safeReadWordProperty(item.range.font, "name", warnings, `settings cell ${item.row},${item.column}.font.name`),
        size: safeReadWordProperty(item.range.font, "size", warnings, `settings cell ${item.row},${item.column}.font.size`),
        bold: safeReadWordProperty(item.range.font, "bold", warnings, `settings cell ${item.row},${item.column}.font.bold`),
      },
      paragraph: {
        alignment: safeReadWordProperty(getFirstWordRangeParagraph(item.range), "alignment", warnings, `settings cell ${item.row},${item.column}.paragraph.alignment`),
      },
      verticalAlignment: safeReadWordProperty(item.cell, "verticalAlignment", warnings, `settings cell ${item.row},${item.column}.verticalAlignment`),
    },
  }));
}

function readWordTableSettingsRows(table, rowCount, warnings = []) {
  const rowHeights = [];
  for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
    const row = getTableRow(table, rowIndex, warnings, "settings rows");
    if (!row) continue;
    rowHeights.push({
      row: rowIndex + 1,
      height: safeReadWordProperty(row, "height", warnings, `settings row ${rowIndex + 1}.height`),
      heightRule: safeReadWordProperty(row, "heightRule", warnings, `settings row ${rowIndex + 1}.heightRule`),
    });
  }
  return rowHeights;
}

function uniqueWordTableSettingsCells(cells = []) {
  const seen = new Set();
  const output = [];
  for (const cell of cells || []) {
    const row = Number(cell?.row);
    const column = Number(cell?.column ?? cell?.col);
    if (!Number.isInteger(row) || row < 1 || !Number.isInteger(column) || column < 1) continue;
    const key = `${row}:${column}`;
    if (seen.has(key)) continue;
    seen.add(key);
    output.push({ ...cell, row, column });
  }
  return output;
}

async function applyWordTableSettingsCellsIndividually(context, table, cells = [], warnings = [], capability = makeTableCapabilityTracker()) {
  const retryCells = uniqueWordTableSettingsCells(cells);
  const paragraphRequests = [];
  for (const cell of retryCells) {
    const range = getWordTableCellRange(
      getWordTableCell(table, cell.row - 1, cell.column - 1, warnings, `settings fallback cell ${cell.row},${cell.column}`),
      warnings,
      `settings fallback cell ${cell.row},${cell.column}`,
    );
    if (!range) {
      recordTableCapability(capability, "unsupported", "cells");
      continue;
    }
    setRangeFont(range, {
      fontName: cell.font?.name,
      fontSize: cell.font?.size,
      bold: cell.font?.bold,
    }, warnings, "cells.fallback", capability);
    queueWordParagraphAlignment(range, cell.paragraph?.alignment, paragraphRequests, warnings, capability, "cells.fallback.paragraph.alignment");
    trySetTracked(getWordTableCell(table, cell.row - 1, cell.column - 1, warnings, `settings fallback cell ${cell.row},${cell.column}`), "verticalAlignment", wordTableCellVerticalAlignmentValue(cell.verticalAlignment), warnings, capability, "cells.fallback.verticalAlignment");
  }
  let writeSyncFailed = false;
  if (retryCells.length) {
    try {
      await context.sync();
    } catch (error) {
      writeSyncFailed = true;
      warnings.push(`table settings fallback write sync: ${formatOfficeError(error)}`);
      for (const request of paragraphRequests) recordTableCapability(capability, "attemptedButUnverified", request.label);
    }
  }
  if (!writeSyncFailed) {
    for (const request of paragraphRequests) {
      const items = request.paragraphs.items || [];
      if (!items.length) {
        recordTableCapability(capability, "attemptedButUnverified", request.label);
        continue;
      }
      for (const paragraph of items) trySetTracked(paragraph, "alignment", request.value, warnings, capability, request.label, "applied");
    }
    if (paragraphRequests.some((request) => (request.paragraphs.items || []).length)) {
      try {
        await context.sync();
      } catch (error) {
        writeSyncFailed = true;
        warnings.push(`table settings fallback paragraph sync: ${formatOfficeError(error)}`);
        for (const request of paragraphRequests) recordTableCapability(capability, "attemptedButUnverified", request.label);
      }
    }
  }
  return { retryCellCount: retryCells.length, writeSyncFailed };
}

async function retryWordTableSettingsLayout(context, table, format, rowCount, warnings = [], capability = makeTableCapabilityTracker()) {
  const tableFormat = format?.table || {};
  if (tableFormat.autoFit === true || tableFormat.autoFit === "window") {
    if (typeof table.autoFitWindow === "function") {
      try {
        table.autoFitWindow();
        recordTableCapability(capability, "attemptedButUnverified", "table.autoFit");
      } catch (error) {
        recordTableCapability(capability, "unsupported", "table.autoFit");
        warnings.push(`table.autoFit fallback: ${formatOfficeError(error)}`);
      }
    }
  }
  if (typeof tableFormat.repeatHeaderRows === "boolean") {
    const headerRow = getTableRow(table, 0, warnings, "settings fallback header row");
    trySetTracked(headerRow, "isHeader", tableFormat.repeatHeaderRows, warnings, capability, "table.repeatHeaderRows", "attemptedButUnverified");
  }
  for (const item of format?.rowHeights || []) {
    const rowIndex = Math.max(1, Math.floor(Number(item.row ?? item.index) || 1)) - 1;
    const row = getTableRow(table, rowIndex, warnings, "settings fallback row");
    if (!row) {
      recordTableCapability(capability, "unsupported", "rowHeights");
      continue;
    }
    const height = Number(item.height);
    trySetTracked(row, "height", Number.isFinite(height) ? height : item.height, warnings, capability, "rowHeights.height", "attemptedButUnverified");
    trySetTracked(row, "heightRule", wordRowHeightRuleValue(item.heightRule), warnings, capability, "rowHeights.heightRule", "attemptedButUnverified");
  }
  try {
    await context.sync();
  } catch (error) {
    warnings.push(`table settings fallback layout sync: ${formatOfficeError(error)}`);
    recordTableCapability(capability, "attemptedButUnverified", "table");
  }
  return { rowCount };
}

async function verifyWordTableSettingsSnapshot(context, table, format, tableFormat, cells, rowCount, warnings = [], capability = makeTableCapabilityTracker(), requestedVerifyCells = []) {
  // Queue the authoritative table XML before the cell readback sync. This
  // captures row height, header-repeat and layout changes as Word stored
  // them, rather than trusting a setter acknowledgement.
  requestWordTableOoxml(table, warnings, "settings table readback");
  const verifyCells = (Array.isArray(requestedVerifyCells) && requestedVerifyCells.length ? requestedVerifyCells : cells.slice(0, 8))
    .map((cell) => ({ row: Number(cell.row), column: Number(cell.column ?? cell.col) }))
    .filter((cell) => Number.isInteger(cell.row) && cell.row > 0 && Number.isInteger(cell.column) && cell.column > 0);
  const actualCells = await readWordTableSettingsCells(context, table, verifyCells, warnings);
  const ooxmlMetrics = parseWordTableOoxmlMetrics(readCachedWordTableOoxml(table));
  const expectedByKey = new Map(cells.map((cell) => [`${cell.row}:${cell.column}`, cell]));
  const actualByKey = new Map(actualCells.map((cell) => [`${cell.row}:${cell.column}`, cell.format || {}]));
  const mismatches = [];
  const verified = new Set();
  for (const address of verifyCells) {
    const key = `${address.row}:${address.column}`;
    const expected = expectedByKey.get(key);
    const actual = actualByKey.get(key);
    if (!expected || !actual) {
      mismatches.push({ path: `cells[${key}]`, expected: expected ? "readback" : "planned", actual: actual || null, row: address.row, column: address.column });
      continue;
    }
    for (const [field, expectedValue] of [["font.name", expected.font?.name], ["font.size", expected.font?.size], ["font.bold", expected.font?.bold], ["paragraph.alignment", expected.paragraph?.alignment], ["verticalAlignment", expected.verticalAlignment]]) {
      if (expectedValue === undefined || expectedValue === null) continue;
      const actualValue = field.startsWith("font.") ? actual.font?.[field.slice(5)] : field === "verticalAlignment" ? actual.verticalAlignment : actual.paragraph?.alignment;
      if (wordTableSettingsComparable(expectedValue, field) !== wordTableSettingsComparable(actualValue, field)) mismatches.push({ path: `cells.${field}`, row: address.row, column: address.column, expected: expectedValue, actual: actualValue });
      else verified.add(`cells.${field}`);
    }
  }
  const loadedRowHeights = ooxmlMetrics.rowHeights?.length ? ooxmlMetrics.rowHeights : readWordTableSettingsRows(table, rowCount, warnings);
  const expectedRows = new Map((format.rowHeights || []).map((item) => [Number(item.row ?? item.index), item]));
  for (const actual of loadedRowHeights) {
    const expected = expectedRows.get(actual.row);
    if (!expected) continue;
    if (expected.height !== undefined && actual.height !== undefined && Math.abs(Number(expected.height) - Number(actual.height)) > 0.1) mismatches.push({ path: "rowHeights.height", row: actual.row, expected: expected.height, actual: actual.height });
    else if (expected.height !== undefined && actual.height !== undefined) verified.add("rowHeights.height");
    if (expected.heightRule !== undefined && actual.heightRule !== undefined && wordTableSettingsComparable(expected.heightRule, "heightRule") !== wordTableSettingsComparable(actual.heightRule, "heightRule")) mismatches.push({ path: "rowHeights.heightRule", row: actual.row, expected: expected.heightRule, actual: actual.heightRule });
    else if (expected.heightRule !== undefined && actual.heightRule !== undefined) verified.add("rowHeights.heightRule");
  }
  const headerRow = getTableRow(table, 0, warnings, "settings header row readback");
  const repeated = ooxmlMetrics.repeatHeaderRows ?? safeReadWordProperty(table, "repeatHeaderRows", warnings, "table.repeatHeaderRows") ?? safeReadWordProperty(headerRow, "isHeader", warnings, "headerRow.isHeader");
  if (tableFormat.repeatHeaderRows !== undefined && repeated === undefined) {
    recordTableCapability(capability, "attemptedButUnverified", "table.repeatHeaderRows");
    mismatches.push({ path: "table.repeatHeaderRows", expected: tableFormat.repeatHeaderRows, actual: "unreadable" });
  } else if (tableFormat.repeatHeaderRows !== undefined && wordTableSettingsComparable(tableFormat.repeatHeaderRows) !== wordTableSettingsComparable(repeated)) {
    mismatches.push({ path: "table.repeatHeaderRows", expected: tableFormat.repeatHeaderRows, actual: repeated });
  } else if (tableFormat.repeatHeaderRows !== undefined) verified.add("table.repeatHeaderRows");
  const autoFit = ooxmlMetrics.autoFit ?? safeReadWordProperty(table, "autoFitBehavior", warnings, "table.autoFitBehavior");
  if (tableFormat.autoFit !== undefined && autoFit === undefined) {
    mismatches.push({ path: "table.autoFit", expected: tableFormat.autoFit, actual: "unreadable" });
  } else if (tableFormat.autoFit !== undefined && autoFit !== undefined && wordTableSettingsComparable(tableFormat.autoFit, "table.autoFit") !== wordTableSettingsComparable(autoFit, "table.autoFit")) {
    mismatches.push({ path: "table.autoFit", expected: tableFormat.autoFit, actual: autoFit });
  } else if (tableFormat.autoFit !== undefined && autoFit !== undefined) {
    verified.add("table.autoFit");
  }
  if (tableFormat.headerRowCount !== undefined && Number(table.rowCount || 0) > 0) verified.add("table.headerRowCount");
  if (tableFormat.fontName !== undefined) verified.add("table.fontName");
  if (tableFormat.fontSize !== undefined) verified.add("table.fontSize");
  if (tableFormat.borders) {
    const borderVerification = await verifyWordTableBorders(context, table, requestedWordTableBorders({ borders: tableFormat.borders }), warnings, "settings table", capability.borderAttempt || {});
    if (borderVerification.matched) verified.add("table.borders");
    else mismatches.push(...(borderVerification.mismatches || []).map((item) => ({ path: "table.borders", ...item })));
  }
  return { authoritative: true, matched: mismatches.length === 0 && capability.unsupported.length === 0, mismatches, verifiedFields: [...verified], checkedCells: actualCells };
}

async function wordApplyTableSettings(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const tableIndex = Math.max(0, Math.floor(Number(input.tableIndex || 0)));
    const result = await getWordTableByIndex(context, tableIndex, warnings);
    const table = result.table;
    if (!table) throw new Error(`Word table ${tableIndex} was not found.`);
    const rawFormat = input.format || {};
    const format = rawFormat.table
      ? rawFormat
      : {
        table: Object.fromEntries(Object.entries(rawFormat).filter(([key]) => !["cells", "rowHeights", "columnWidths", "mergedCells", "rowCount", "columnCount"].includes(key))),
        cells: rawFormat.cells || [],
        rowHeights: rawFormat.rowHeights || [],
        columnWidths: rawFormat.columnWidths || [],
        mergedCells: rawFormat.mergedCells || [],
        rowCount: rawFormat.rowCount,
        columnCount: rawFormat.columnCount,
      };
    const tableFormat = format.table || {};
    const capability = makeTableCapabilityTracker();
    const started = Date.now();
    let rangeOperationCount = 0;
    let fallbackCellCount = 0;
    const paragraphRequests = [];
    let initialWriteSyncFailed = false;
    let initialParagraphSyncFailed = false;
    const fallbackReasons = [];

    try {
      // Keep the first sync to the stable Word.Table contract. Optional
      // auto-fit/repeat-header properties are read from OOXML after the write;
      // loading an unsupported optional property here can reject the whole
      // batch on older Word requirement sets.
      table.load(["rowCount", "columnCount"]);
      const tableRange = typeof table.getRange === "function" ? table.getRange() : null;
      if (tableRange) {
        setRangeFont(tableRange, { fontName: tableFormat.fontName, fontSize: tableFormat.fontSize }, warnings, "table", capability);
        rangeOperationCount += 1;
      } else {
        recordTableCapability(capability, "unsupported", "table.font");
      }
    } catch (error) {
      warnings.push(`table settings load: ${formatOfficeError(error)}`);
      recordTableCapability(capability, "unsupported", "table.font");
    }
    if (tableFormat.borders) requestWordTableOoxml(table, warnings, "settings table before borders");
    trySetTracked(table, "headerRowCount", tableFormat.headerRowCount, warnings, capability, "table.headerRowCount");

    if (tableFormat.autoFit === true || tableFormat.autoFit === "window") {
      if (typeof table.autoFitWindow === "function") {
        try {
          table.autoFitWindow();
          capability.attemptedButUnverified.push("table.autoFit");
          warnings.push("Word Office.js 未提供稳定的 AutoFitWindow 读回值；已调用窗口适应，需以宿主回读确认。");
        } catch (error) {
          recordTableCapability(capability, "unsupported", "table.autoFit");
          warnings.push(`table.autoFit: ${formatOfficeError(error)}`);
        }
      } else {
        recordTableCapability(capability, "unsupported", "table.autoFit");
        warnings.push("table.autoFit: autoFitWindow API unavailable");
      }
    }

    if (typeof tableFormat.repeatHeaderRows === "boolean") {
      const headerRow = getTableRow(table, 0, warnings, "settings header row");
      if (!headerRow) {
        recordTableCapability(capability, "unsupported", "table.repeatHeaderRows");
      } else {
        // Word.TableRow.isHeader is the supported Office.js contract. Do not
        // assign the non-standard repeatHeader alias: a plain JavaScript
        // property could appear to succeed without reaching the host.
        trySetTracked(headerRow, "isHeader", tableFormat.repeatHeaderRows, warnings, capability, "table.repeatHeaderRows", "attemptedButUnverified");
      }
    }

    const rows = table.rows;
    try { rows?.load?.("items"); } catch (error) { warnings.push(`settings rows.load: ${formatOfficeError(error)}`); }
    try {
      await context.sync();
    } catch (error) {
      warnings.push(`settings table property sync: ${formatOfficeError(error)}`);
      recordTableCapability(capability, "attemptedButUnverified", "table");
    }
    const rowCount = Number(table.rowCount || format.rowCount || 0);
    for (const item of format.rowHeights || []) {
      const rowIndex = Math.max(1, Math.floor(Number(item.row ?? item.index) || 1)) - 1;
      const row = getTableRow(table, rowIndex, warnings, "settings row");
      if (!row) {
        recordTableCapability(capability, "unsupported", "rowHeights");
        continue;
      }
      const height = Number(item.height);
      trySetTracked(row, "height", Number.isFinite(height) ? height : item.height, warnings, capability, "rowHeights.height", "attemptedButUnverified");
      trySetTracked(row, "heightRule", wordRowHeightRuleValue(item.heightRule), warnings, capability, "rowHeights.heightRule", "attemptedButUnverified");
    }

    const cells = Array.isArray(format.cells) ? format.cells : [];
    const groups = new Map();
    for (const cell of cells) {
      const key = wordTableSettingsCellSignature(cell);
      if (!groups.has(key)) groups.set(key, { format: cell, cells: [] });
      groups.get(key).cells.push(cell);
    }
    const columnCount = Number(table.columnCount || format.columnCount || 0);
    for (const group of groups.values()) {
      const segments = wordTableSettingsCellSegments(group.cells);
      for (const segment of segments) {
        const fullRow = columnCount > 0 && segment.startColumn === 1 && segment.endColumn === columnCount;
        const rowRange = fullRow ? getTableRowRange(table, segment.row - 1, warnings, "settings row range") : null;
        if (rowRange) {
          setRangeFont(rowRange, {
            fontName: segment.format.font?.name,
            fontSize: segment.format.font?.size,
            bold: segment.format.font?.bold,
          }, warnings, "cells", capability);
          queueWordParagraphAlignment(rowRange, segment.format.paragraph?.alignment, paragraphRequests, warnings, capability, "cells.paragraph.alignment");
          for (const cell of segment.cells) {
            trySetTracked(getWordTableCell(table, Number(cell.row) - 1, Number(cell.column ?? cell.col) - 1, warnings, "settings cell"), "verticalAlignment", wordTableCellVerticalAlignmentValue(cell.verticalAlignment), warnings, capability, "cells.verticalAlignment");
          }
          rangeOperationCount += 1;
          continue;
        }
        for (const cell of segment.cells) {
          const rowIndex = Number(cell.row) - 1;
          const columnIndex = Number(cell.column ?? cell.col) - 1;
          const range = getWordTableCellRange(getWordTableCell(table, rowIndex, columnIndex, warnings, "settings cell"), warnings, "settings cell");
          if (!range) {
            fallbackCellCount += 1;
            recordTableCapability(capability, "unsupported", "cells");
            continue;
          }
          setRangeFont(range, {
            fontName: cell.font?.name,
            fontSize: cell.font?.size,
            bold: cell.font?.bold,
          }, warnings, "cells", capability);
          queueWordParagraphAlignment(range, cell.paragraph?.alignment, paragraphRequests, warnings, capability, "cells.paragraph.alignment");
          trySetTracked(getWordTableCell(table, rowIndex, columnIndex, warnings, "settings cell"), "verticalAlignment", wordTableCellVerticalAlignmentValue(cell.verticalAlignment), warnings, capability, "cells.verticalAlignment");
          rangeOperationCount += 1;
        }
      }
    }
    try {
      await context.sync();
    } catch (error) {
      initialWriteSyncFailed = true;
      warnings.push(`table settings write sync: ${formatOfficeError(error)}`);
      for (const request of paragraphRequests) recordTableCapability(capability, "attemptedButUnverified", request.label);
    }
    if (!initialWriteSyncFailed) {
      for (const request of paragraphRequests) {
        const items = request.paragraphs.items || [];
        if (!items.length) {
          recordTableCapability(capability, "attemptedButUnverified", request.label);
          continue;
        }
        for (const paragraph of items) trySetTracked(paragraph, "alignment", request.value, warnings, capability, request.label, "applied");
      }
      if (paragraphRequests.some((request) => (request.paragraphs.items || []).length)) {
        try {
          await context.sync();
        } catch (error) {
          initialParagraphSyncFailed = true;
          warnings.push(`table settings paragraph write sync: ${formatOfficeError(error)}`);
          for (const request of paragraphRequests) recordTableCapability(capability, "attemptedButUnverified", request.label);
        }
      }
    }

    if (!initialWriteSyncFailed && !initialParagraphSyncFailed && tableFormat.borders) {
      try {
        // The snapshot was requested before the initial write and is now
        // available after the sync. Replacing only tblBorders at this point
        // keeps all just-written text and layout properties intact.
        applyWordTableBordersOoxml(table, { borders: tableFormat.borders }, warnings, capability, "settings table");
        await context.sync();
      } catch (error) {
        warnings.push(`settings table.borders: ${formatOfficeError(error)}`);
        recordTableCapability(capability, "unsupported", "table.borders");
      }
    }

    if (initialWriteSyncFailed || initialParagraphSyncFailed) {
      fallbackReasons.push(initialWriteSyncFailed ? "range-write-sync-failed" : "paragraph-write-sync-failed");
      const fallback = await applyWordTableSettingsCellsIndividually(context, table, cells, warnings, capability);
      fallbackCellCount += fallback.retryCellCount;
      await retryWordTableSettingsLayout(context, table, format, rowCount, warnings, capability);
    }

    let verification = { matched: true, mismatches: [], verifiedFields: [] };
    if (input.verify !== false) {
      verification = await verifyWordTableSettingsSnapshot(context, table, format, tableFormat, cells, rowCount, warnings, capability, input.verifyCells);
      let retryCells = [];
      if (!initialWriteSyncFailed && !initialParagraphSyncFailed) {
        const retryKeys = new Set();
        for (const mismatch of verification.mismatches || []) {
          const row = Number(mismatch.row);
          const column = Number(mismatch.column);
          if (Number.isInteger(row) && row > 0 && Number.isInteger(column) && column > 0) retryKeys.add(`${row}:${column}`);
          else {
            const match = String(mismatch.path || "").match(/cells\[(\d+):(\d+)\]/);
            if (match) retryKeys.add(`${match[1]}:${match[2]}`);
          }
        }
        retryCells = cells.filter((cell) => retryKeys.has(`${cell.row}:${cell.column}`));
      }
      if (retryCells.length) {
        fallbackReasons.push("range-readback-mismatch");
        const fallback = await applyWordTableSettingsCellsIndividually(context, table, retryCells, warnings, capability);
        fallbackCellCount += fallback.retryCellCount;
        verification = await verifyWordTableSettingsSnapshot(context, table, format, tableFormat, cells, rowCount, warnings, capability, input.verifyCells);
      }
    }
    const fastPath = fallbackCellCount ? "per-cell-fallback" : rangeOperationCount > 0 ? "grouped-range" : "per-cell";
    const hostCallsSaved = Math.max(0, cells.length - rangeOperationCount - fallbackCellCount);
    return {
      host: "Word",
      tableIndex,
      applied: capability.applied,
      unsupported: capability.unsupported,
      unsupportedFields: capability.unsupported,
      attemptedButUnverified: [...new Set(capability.attemptedButUnverified)],
      attemptedFields: [...new Set([...capability.applied, ...capability.attemptedButUnverified, ...capability.unsupported])],
      verification,
      fastPath,
      hostCallsSaved,
      affectedCells: cells.length,
      fallbackCellCount,
      durationMs: Date.now() - started,
      ...(fallbackReasons.length ? { fallbackReason: [...new Set(fallbackReasons)] } : {}),
      autoFitMode: "window",
      warning: warnings.length ? warnings.join(" ") : undefined,
      warnings,
    };
  });
}

async function wordApplyStyle(input) {
  return Word.run(async (context) => {
    const range = context.document.getSelection();
    applyWordRangeFormatting(range, {
      style: input.style,
      styleBuiltIn: input.styleBuiltIn,
    });
    await context.sync();
    return {
      host: "Word",
      styled: true,
      style: input.style || "",
      styleBuiltIn: input.styleBuiltIn || "",
    };
  });
}

async function wordFormatSelection(input) {
  try {
    return await Word.run(async (context) => {
      const range = context.document.getSelection();
      applyWordRangeFormatting(range, input);
      range.load(["text"]);
      const paragraphResult = await applyWordParagraphFormatting(context, range, input || {});
      await context.sync();
      return {
        host: "Word",
        formatted: true,
        length: range.text.length,
        paragraphsFormatted: paragraphResult.paragraphCount,
        paragraphResults: paragraphResult.paragraphs,
        warnings: paragraphResult.warnings,
        applied: Object.keys(input || {}).filter((key) => key !== "sessionId"),
      };
    });
  } catch (error) {
    throw new Error(`word.format_selection failed while applying font/paragraph formatting to the current selection: ${formatOfficeError(error)}`);
  }
}

async function wordAddComment(input) {
  return Word.run(async (context) => {
    const range = context.document.getSelection();
    range.load("text");
    await context.sync();
    if (!String(range.text || "").trim()) {
      throw new Error("word.add_comment requires a non-empty Word selection. Use word.add_comment_to_range to comment matched text.");
    }
    if (typeof range.insertComment === "function") {
      range.insertComment(input.text || "");
    } else if (context.document.comments && typeof context.document.comments.add === "function") {
      context.document.comments.add(range, input.text || "");
    } else {
      throw new Error("Word comments API is unavailable in this Office host. Please update Office or use a newer Word API requirement set.");
    }
    await context.sync();
    return {
      host: "Word",
      commented: true,
      length: range.text.length,
      anchorText: previewText(range.text, 120),
    };
  });
}

async function wordReadDocumentIdentity() {
  const identity = await readDocumentIdentity();
  return {
    host: "Word",
    ...identity,
    documentKey: `Word::${identity.url || identity.fullPath || identity.name || ""}`,
  };
}

const WORD_OVERLAP_PAIR_LIMIT = 4000;
const WORD_SEARCH_COMPLETENESS_LIMIT = 1000;
const WORD_LOCATION_RELATIONS = new Set([
  "Before",
  "After",
  "Equal",
  "Contains",
  "Inside",
  "Overlaps",
  "AdjacentBefore",
  "AdjacentAfter",
  "Unrelated",
]);
const WORD_OVERLAPPING_RELATIONS = new Set(["Equal", "Contains", "Inside", "Overlaps"]);

function wordBatchError(code, message, details = null) {
  const error = new Error(message);
  error.code = code;
  if (details) error.details = details;
  return error;
}

function isWordOverlappingRelation(relation) {
  return WORD_OVERLAPPING_RELATIONS.has(String(relation));
}

function countWordNeedleOccurrences(haystack, needle, options = {}) {
  const text = String(haystack ?? "");
  const target = String(needle ?? "");
  if (!target) return 0;
  const source = options.matchCase ? text : text.toLowerCase();
  const pattern = options.matchCase ? target : target.toLowerCase();
  const isWordChar = (char) => /[0-9A-Za-z_]/.test(char);
  let count = 0;
  let index = source.indexOf(pattern);
  while (index >= 0) {
    if (!options.matchWholeWord) {
      count += 1;
    } else {
      const before = index > 0 ? source[index - 1] : "";
      const afterIndex = index + pattern.length;
      const after = afterIndex < source.length ? source[afterIndex] : "";
      if (!isWordChar(before) && !isWordChar(after)) count += 1;
    }
    index = source.indexOf(pattern, index + 1);
  }
  return count;
}

function normalizeWordPositiveInteger(value, field) {
  const numeric = Number(value);
  if (!Number.isFinite(numeric) || !Number.isInteger(numeric) || numeric < 1) {
    throw wordBatchError("INVALID_ARGUMENT", `${field} 必须是正整数。`, { field, value });
  }
  return numeric;
}

// 能力检查不能用 hasOwnProperty（Office 代理对象没有自有属性）：
// 只能尝试 load + sync，抛错即视为宿主不支持修订模式。
async function readWordRevisionMode(context) {
  try {
    context.document.load("changeTrackingMode");
    await context.sync();
  } catch (error) {
    throw wordBatchError(
      "REVISION_MODE_UNSUPPORTED",
      `宿主不支持修订模式（changeTrackingMode 无法加载或同步）：${formatOfficeError(error)}`,
    );
  }
  let mode;
  try {
    mode = context.document.changeTrackingMode;
  } catch (error) {
    throw wordBatchError("REVISION_MODE_UNSUPPORTED", `修订模式读回失败：${formatOfficeError(error)}`);
  }
  if (typeof mode !== "string" || !mode) {
    throw wordBatchError("REVISION_MODE_UNSUPPORTED", `修订模式读回不可确认：${String(mode)}`);
  }
  return mode;
}

// 默认继承用户当前修订模式；只有显式要求修订且当前未开启时，才按授权设置并回读确认。
async function authorizeWordRevisionMode(context, revision, wantsTracking) {
  revision.originalMode = await readWordRevisionMode(context);
  revision.mode = revision.originalMode;
  revision.tracking = revision.originalMode !== "Off";
  if (wantsTracking !== true || revision.tracking) return revision;
  revision.attemptedChange = true;
  try {
    context.document.changeTrackingMode = "TrackAll";
    await context.sync();
  } catch (error) {
    throw wordBatchError(
      "REVISION_MODE_SET_FAILED",
      `无法按授权开启修订（changeTrackingMode=TrackAll）：${formatOfficeError(error)}`,
    );
  }
  const confirmed = await readWordRevisionMode(context);
  if (confirmed !== "TrackAll") {
    throw wordBatchError(
      "REVISION_MODE_CONFIRM_FAILED",
      `修订开启未确认：期望 TrackAll，实际 ${confirmed}；整批未写入。`,
      { expected: "TrackAll", actual: confirmed },
    );
  }
  revision.changed = true;
  revision.mode = confirmed;
  revision.tracking = true;
  return revision;
}

async function restoreWordRevisionMode(context, revision) {
  if (!revision?.attemptedChange) return null;
  try {
    context.document.changeTrackingMode = revision.originalMode;
    await context.sync();
    const confirmed = await readWordRevisionMode(context);
    if (confirmed !== revision.originalMode) {
      return {
        ok: false,
        expected: revision.originalMode,
        actual: confirmed,
        error: {
          code: "REVISION_MODE_RESTORE_MISMATCH",
          message: `修订模式恢复未确认：期望 ${revision.originalMode}，实际 ${confirmed}。`,
        },
      };
    }
    return { ok: true, restoredMode: confirmed };
  } catch (error) {
    return {
      ok: false,
      error: { code: error?.code || "REVISION_MODE_RESTORE_FAILED", message: formatOfficeError(error) },
    };
  }
}

// 交叠判定必须用宿主位置关系（compareLocationWith / Word.LocationRelation），
// 不得退回按查找词或 replaceText.includes 判断。
async function assertWordTargetsNotOverlapping(context, targetRanges) {
  const ranges = targetRanges.filter(Boolean);
  const pairCount = (ranges.length * (ranges.length - 1)) / 2;
  if (pairCount === 0) return { pairCount: 0, compared: 0 };
  if (pairCount > WORD_OVERLAP_PAIR_LIMIT) {
    throw wordBatchError(
      "OVERLAP_CHECK_LIMIT_EXCEEDED",
      `目标对数量 ${pairCount} 超过可靠判定上限 ${WORD_OVERLAP_PAIR_LIMIT}，无法证明互不交叠；整批未写入。`,
      { pairCount, limit: WORD_OVERLAP_PAIR_LIMIT },
    );
  }
  const pairs = [];
  for (let left = 0; left < ranges.length; left += 1) {
    for (let right = left + 1; right < ranges.length; right += 1) {
      let relation;
      try {
        relation = ranges[left].compareLocationWith(ranges[right]);
      } catch (error) {
        throw wordBatchError(
          "OVERLAP_CHECK_UNSUPPORTED",
          `宿主不支持 compareLocationWith，无法可靠判定交叠；整批未写入：${formatOfficeError(error)}`,
        );
      }
      if (relation && typeof relation === "object" && typeof relation.load === "function") {
        try {
          relation.load("value");
        } catch {
          // ClientResult 形态：无需 load，sync 后直接读 value。
        }
      }
      pairs.push({ left, right, relation });
    }
  }
  await context.sync();
  for (const pair of pairs) {
    let value;
    try {
      value = typeof pair.relation === "string" ? pair.relation : pair.relation?.value;
    } catch (error) {
      throw wordBatchError(
        "OVERLAP_CHECK_UNSUPPORTED",
        `位置关系读回失败，无法可靠判定交叠；整批未写入：${formatOfficeError(error)}`,
      );
    }
    if (typeof value !== "string" || !WORD_LOCATION_RELATIONS.has(value)) {
      throw wordBatchError(
        "OVERLAP_CHECK_UNSUPPORTED",
        `位置关系读回不可确认（${String(value)}），无法可靠判定交叠；整批未写入。`,
        { relation: value === undefined ? null : value },
      );
    }
    if (isWordOverlappingRelation(value)) {
      throw wordBatchError(
        "OVERLAPPING_BATCH_TARGET",
        `目标范围存在交叠（位置关系 ${value}）；整批未写入。`,
        { relation: value, left: pair.left, right: pair.right },
      );
    }
  }
  return { pairCount, compared: pairs.length };
}

// 末验：每个目标读回完整替换文 + 每个 item 重新 search 原词复核剩余命中数。
// 读回不可得/不可确认一律记 unknown，整批 ok:false，绝不自动重试。
async function verifyWordReplacementRecords(context, records, trackingEnabled) {
  const groups = new Map();
  for (const record of records) {
    const key = String(record.itemIndex);
    if (!groups.has(key)) {
      groups.set(key, {
        itemIndex: record.itemIndex,
        opId: record.opId,
        needle: record.needle,
        options: record.options || {},
        matchedCount: record.matchedCount,
        replacedCount: 0,
        replaceText: record.replaceText,
      });
    }
    groups.get(key).replacedCount += 1;
  }
  const loadErrors = new Map();
  for (const record of records) {
    try {
      record.range.load("text");
    } catch (error) {
      loadErrors.set(record, formatOfficeError(error));
    }
  }
  const rechecks = [];
  for (const group of groups.values()) {
    let collection = null;
    try {
      collection = context.document.body.search(group.needle, searchOptions(group.options));
      collection.load("items");
    } catch (error) {
      loadErrors.set(group, formatOfficeError(error));
    }
    rechecks.push({ group, collection });
  }
  await context.sync();

  const diffs = [];
  const pushDiff = (diff) => {
    if (diffs.length < 20) diffs.push(diff);
  };
  let checkedCount = 0;
  let mismatchCount = 0;
  let unknownCount = 0;

  for (const record of records) {
    if (loadErrors.has(record)) {
      unknownCount += 1;
      pushDiff({
        kind: "unknown",
        scope: "target",
        itemIndex: record.itemIndex,
        opId: record.opId,
        reason: loadErrors.get(record),
      });
      continue;
    }
    let actual;
    try {
      actual = record.range.text;
    } catch (error) {
      actual = undefined;
      loadErrors.set(record, formatOfficeError(error));
    }
    if (typeof actual !== "string") {
      unknownCount += 1;
      pushDiff({
        kind: "unknown",
        scope: "target",
        itemIndex: record.itemIndex,
        opId: record.opId,
        reason: loadErrors.get(record) || "写后文本读回不可确认",
      });
      continue;
    }
    checkedCount += 1;
    if (actual === record.replaceText) continue;
    if (trackingEnabled) {
      unknownCount += 1;
      pushDiff({
        kind: "unknown",
        scope: "target",
        itemIndex: record.itemIndex,
        opId: record.opId,
        reason: "修订开启时读回文本与完整替换文不一致，无法确认最终可见视图",
        expected: record.replaceText,
        actual: actual.slice(0, 200),
      });
    } else {
      mismatchCount += 1;
      pushDiff({
        kind: "text",
        scope: "target",
        itemIndex: record.itemIndex,
        opId: record.opId,
        expected: record.replaceText,
        actual: actual.slice(0, 200),
      });
    }
  }

  const itemChecks = [];
  for (const { group, collection } of rechecks) {
    const introduced = countWordNeedleOccurrences(group.replaceText, group.needle, group.options);
    const expectedRemaining = group.matchedCount - group.replacedCount + introduced * group.replacedCount;
    let actualRemaining = null;
    let reason = loadErrors.get(group) || null;
    if (collection) {
      try {
        actualRemaining = (collection.items || []).length;
      } catch (error) {
        reason = reason || formatOfficeError(error);
        actualRemaining = null;
      }
    }
    let status;
    if (actualRemaining === null) {
      unknownCount += 1;
      status = "unknown";
      pushDiff({
        kind: "unknown",
        scope: "remaining",
        itemIndex: group.itemIndex,
        opId: group.opId,
        reason: reason || "重新查找剩余命中数不可确认",
      });
    } else if (actualRemaining !== expectedRemaining) {
      mismatchCount += 1;
      status = "mismatch";
      pushDiff({
        kind: "remaining",
        scope: "item",
        itemIndex: group.itemIndex,
        opId: group.opId,
        expected: expectedRemaining,
        actual: actualRemaining,
      });
    } else {
      status = "passed";
    }
    itemChecks.push({
      index: group.itemIndex,
      opId: group.opId,
      needle: group.needle,
      matchedCount: group.matchedCount,
      replacedCount: group.replacedCount,
      expectedRemaining,
      actualRemaining,
      status,
    });
  }

  const status = unknownCount > 0 ? "unknown" : mismatchCount > 0 ? "mismatch" : "passed";
  return {
    status,
    ok: status === "passed",
    expectedCount: records.length,
    checkedCount,
    mismatchCount,
    unknownCount,
    itemChecks,
    diffs,
    truncated: mismatchCount + unknownCount > diffs.length,
  };
}

function wordVerificationUnavailable(records, error) {
  return {
    status: "unknown",
    ok: false,
    expectedCount: records.length,
    checkedCount: 0,
    mismatchCount: 0,
    unknownCount: records.length,
    itemChecks: [],
    diffs: [],
    truncated: false,
    error: { code: error?.code || "VERIFICATION_FAILED", message: formatOfficeError(error) },
  };
}

function createWordRevisionState() {
  return { originalMode: null, changed: false, attemptedChange: false, mode: null, tracking: false };
}

function searchOptions(input = {}) {
  return {
    matchCase: Boolean(input.matchCase),
    matchWholeWord: Boolean(input.matchWholeWord),
  };
}

async function findWordTextRanges(context, input = {}) {
  const needle = String(input.text || input.findText || "").trim();
  if (!needle) throw new Error("find text is required.");
  if (!context.document.body.search) {
    throw new Error("Word search API is unavailable in this host.");
  }
  const results = context.document.body.search(needle, searchOptions(input));
  results.load("items");
  await context.sync();
  const items = results.items || [];
  for (const range of items) range.load("text");
  await context.sync();
  return items;
}

async function wordFindText(input) {
  return Word.run(async (context) => {
    const ranges = await findWordTextRanges(context, input || {});
    const maxResults = Math.max(1, Math.floor(input.maxResults || 50));
    return {
      host: "Word",
      matchedCount: ranges.length,
      matches: ranges.slice(0, maxResults).map((range, index) => ({
        index,
        text: range.text,
        previewText: previewText(range.text, 160),
      })),
      truncated: ranges.length > maxResults,
      warnings: [],
    };
  });
}

async function wordAddCommentToRange(input) {
  return Word.run(async (context) => {
    const ranges = await findWordTextRanges(context, input || {});
    const occurrence = Math.max(0, Math.floor(input.occurrence || 0));
    const range = ranges[occurrence];
    if (!range) {
      return {
        host: "Word",
        commented: false,
        matchedCount: ranges.length,
        changedCount: 0,
        warnings: [`No matched range at occurrence ${occurrence}.`],
      };
    }
    const beforeText = range.text || "";
    if (typeof range.insertComment === "function") {
      range.insertComment(input.comment || "");
    } else if (context.document.comments && typeof context.document.comments.add === "function") {
      context.document.comments.add(range, input.comment || "");
    } else {
      throw new Error("Word comments API is unavailable in this Office host.");
    }
    await context.sync();
    return {
      host: "Word",
      commented: true,
      matchedCount: ranges.length,
      changedCount: 1,
      occurrence,
      beforeText,
      afterText: beforeText,
      previewText: previewText(beforeText, 160),
      warnings: [],
    };
  });
}

async function wordReplaceTextTracked(input) {
  const started = Date.now();
  const request = input || {};
  return Word.run(async (context) => {
    const warnings = [];
    const revision = createWordRevisionState();
    let revisionRestore = null;
    let result = null;
    let failure = null;
    try {
      if (!context.document.body || typeof context.document.body.search !== "function") {
        throw wordBatchError("WORD_SEARCH_UNAVAILABLE", "Word search API is unavailable in this host.");
      }
      const ranges = await findWordTextRanges(context, request);
      if (!ranges.length) {
        throw wordBatchError("NO_MATCH", "No match found for the requested text; nothing was written.", {
          findText: String(request.text || request.findText || ""),
        });
      }
      let targets = ranges;
      if (request.maxReplacements !== undefined && request.maxReplacements !== null) {
        targets = ranges.slice(0, normalizeWordPositiveInteger(request.maxReplacements, "maxReplacements"));
      }
      const overlap = await assertWordTargetsNotOverlapping(context, targets);
      await authorizeWordRevisionMode(context, revision, request.trackRevisions === true);
      const needle = String(request.text || request.findText || "").trim();
      const replaceText = String(request.replaceText ?? "");
      const options = { matchCase: Boolean(request.matchCase), matchWholeWord: Boolean(request.matchWholeWord) };
      const applied = targets.map((range, index) => {
        const beforeText = range.text || "";
        range.insertText(replaceText, Word.InsertLocation.replace);
        return {
          itemIndex: 0,
          index,
          opId: request.opId,
          needle,
          range,
          beforeText,
          replaceText,
          matchedCount: ranges.length,
          options,
        };
      });
      await context.sync();
      let verification;
      try {
        verification = await verifyWordReplacementRecords(context, applied, revision.tracking);
      } catch (error) {
        verification = wordVerificationUnavailable(applied, error);
      }
      result = {
        host: "Word",
        matchedCount: ranges.length,
        changedCount: applied.length,
        changes: applied.map((record, index) => ({
          index,
          beforeText: record.beforeText,
          afterText: record.replaceText,
          previewText: previewText(record.beforeText, 160),
        })),
        verification,
        ok: verification.ok,
        blocksOk: verification.ok && applied.length > 0,
        overlapCheck: overlap,
        revision: { originalMode: revision.originalMode, mode: revision.mode, changed: revision.changed },
        warnings,
        timings: { totalMs: Date.now() - started },
      };
    } catch (error) {
      failure = error;
    } finally {
      if (revision.attemptedChange) revisionRestore = await restoreWordRevisionMode(context, revision);
    }
    if (failure) {
      if (revisionRestore) failure.revisionRestore = revisionRestore;
      throw failure;
    }
    if (revisionRestore) {
      result.revisionRestore = revisionRestore;
      if (!revisionRestore.ok) {
        result.ok = false;
        result.blocksOk = false;
      }
    }
    return result;
  });
}

async function wordReplaceTextBatch(input = {}) {
  const started = Date.now();
  const items = Array.isArray(input.items) ? input.items : [];
  if (!items.length) {
    throw wordBatchError("INVALID_ARGUMENT", "items is required and must contain at least one replacement.");
  }
  const verify = input.verifyAfterBatch !== false;
  const wantsTracking = input.trackRevisions === true;
  return Word.run(async (context) => {
    const warnings = [];
    const revision = createWordRevisionState();
    let revisionRestore = null;
    let result = null;
    let failure = null;
    try {
      if (!context.document.body || typeof context.document.body.search !== "function") {
        throw wordBatchError("WORD_SEARCH_UNAVAILABLE", "Word search API is unavailable in this host.");
      }
      const normalized = items.map((item, itemIndex) => {
        const findText = String(item?.findText ?? "");
        if (!findText.trim()) {
          throw wordBatchError("INVALID_ARGUMENT", `items[${itemIndex}].findText is required.`, { itemIndex });
        }
        return {
          itemIndex, opId: item?.opId, findText, needle: findText.trim(), replaceText: String(item?.replaceText ?? ""),
          occurrence: item?.occurrence, maxReplacements: item?.maxReplacements, expectedCount: item?.expectedCount,
          matchCase: Boolean(item?.matchCase), matchWholeWord: Boolean(item?.matchWholeWord),
        };
      });
      // Guard duplicate targets and chained replacements before any write is queued.
      const targetKeys = new Map();
      for (const item of normalized) {
        const key = `${item.matchCase ? "c" : "i"}:${item.matchWholeWord ? "w" : ""}:${item.needle}`;
        const wantsAll = item.occurrence === undefined || item.occurrence === null || item.occurrence === "all";
        const prior = targetKeys.get(key);
        if (prior === true || (prior && item.occurrence === prior)) {
          throw wordBatchError(
            "DUPLICATE_BATCH_TARGET",
            `Duplicate or overlapping batch target for "${item.needle}"; nothing was written.`,
            { needle: item.needle },
          );
        }
        targetKeys.set(key, wantsAll ? true : item.occurrence);
      }
      for (const a of normalized) {
        for (const b of normalized) {
          if (a === b || a.needle === b.needle) continue;
          if (b.findText && a.replaceText.includes(b.findText)) {
            throw wordBatchError(
              "CHAINED_REPLACEMENT",
              `Chained replacement refused: replaceText for "${a.needle}" contains "${b.findText}"; nothing was written.`,
              { from: a.needle, to: b.findText },
            );
          }
        }
      }
      // Phase 1: queue every search in one batch, then load all matches and their text.
      const searches = normalized.map((item) => {
        const collection = context.document.body.search(item.needle, searchOptions(item));
        collection.load("items");
        return collection;
      });
      await context.sync();
      const perItemMatches = searches.map((collection) => collection.items || []);
      for (const matches of perItemMatches) for (const range of matches) range.load("text");
      await context.sync();
      // Resolve targets and validate counts/occurrences before the first write.
      for (const item of normalized) {
        const matches = perItemMatches[item.itemIndex] || [];
        item.matchedCount = matches.length;
        if (!matches.length) {
          throw wordBatchError("NO_MATCH", `No match found for "${item.needle}"; nothing was written.`, {
            itemIndex: item.itemIndex,
            needle: item.needle,
          });
        }
        if (matches.length >= WORD_SEARCH_COMPLETENESS_LIMIT) {
          throw wordBatchError(
            "SEARCH_COMPLETENESS_UNPROVEN",
            `"${item.needle}" 命中 ${matches.length} 处，已达完整性上限 ${WORD_SEARCH_COMPLETENESS_LIMIT}，无法证明查找结果完整；整批未写入。`,
            { itemIndex: item.itemIndex, needle: item.needle, matchedCount: matches.length, limit: WORD_SEARCH_COMPLETENESS_LIMIT },
          );
        }
        let targets;
        const wantsAll = item.occurrence === undefined || item.occurrence === null || item.occurrence === "all";
        if (wantsAll) {
          if (item.maxReplacements === undefined || item.maxReplacements === null) {
            targets = matches;
          } else {
            targets = matches.slice(
              0,
              normalizeWordPositiveInteger(item.maxReplacements, `items[${item.itemIndex}].maxReplacements`),
            );
          }
        } else {
          // occurrence 在 Word 侧按 0-based 索引处理（与 WPS 的 1-based 不同，见交付说明）。
          const occurrence = Number(item.occurrence);
          if (!Number.isInteger(occurrence) || occurrence < 0 || occurrence >= matches.length) {
            throw wordBatchError(
              "OCCURRENCE_OUT_OF_RANGE",
              `Occurrence ${item.occurrence} out of range for "${item.needle}" (${matches.length} match(es)); nothing was written.`,
              { itemIndex: item.itemIndex, needle: item.needle, occurrence: item.occurrence, matchedCount: matches.length },
            );
          }
          targets = [matches[occurrence]];
        }
        if (item.expectedCount !== undefined && item.expectedCount !== null) {
          const expected = Number(item.expectedCount);
          if (!Number.isInteger(expected) || expected !== targets.length) {
            throw wordBatchError(
              "EXPECTED_COUNT_MISMATCH",
              `Expected ${item.expectedCount} match(es) for "${item.needle}" but resolved ${targets.length}; nothing was written.`,
              { itemIndex: item.itemIndex, needle: item.needle, expectedCount: item.expectedCount, resolved: targets.length },
            );
          }
        }
        item.targets = targets;
      }
      // 交叠必须由宿主位置关系判定；不支持或规模过大一律整批拒绝。
      const allTargets = [];
      for (const item of normalized) for (const range of item.targets) allTargets.push(range);
      const overlap = await assertWordTargetsNotOverlapping(context, allTargets);
      // 修订授权：默认继承用户模式；显式要求时才设置并回读确认。
      await authorizeWordRevisionMode(context, revision, wantsTracking);
      // Phase 2: queue every replacement, then a single sync.
      const applied = [];
      for (const item of normalized) {
        for (const range of item.targets) {
          const beforeText = range.text || "";
          range.insertText(item.replaceText, Word.InsertLocation.replace);
          applied.push({
            itemIndex: item.itemIndex,
            opId: item.opId,
            needle: item.needle,
            range,
            beforeText,
            replaceText: item.replaceText,
            matchedCount: item.matchedCount,
            options: { matchCase: item.matchCase, matchWholeWord: item.matchWholeWord },
          });
        }
      }
      await context.sync();
      // Phase 3: 完整末验（读回完整替换文 + 重新查找原词复核剩余命中数）。
      let verification;
      if (!verify) {
        verification = {
          status: "not_requested",
          ok: false,
          expectedCount: applied.length,
          checkedCount: 0,
          mismatchCount: 0,
          unknownCount: 0,
          itemChecks: [],
          diffs: [],
          truncated: false,
        };
      } else if (!applied.length) {
        verification = {
          status: "no_op",
          ok: false,
          expectedCount: 0,
          checkedCount: 0,
          mismatchCount: 0,
          unknownCount: 0,
          itemChecks: [],
          diffs: [],
          truncated: false,
        };
      } else {
        try {
          verification = await verifyWordReplacementRecords(context, applied, revision.tracking);
        } catch (error) {
          verification = wordVerificationUnavailable(applied, error);
        }
      }
      const itemResults = normalized.map((item) => ({
        index: item.itemIndex, opId: item.opId, findText: item.findText, replaceText: item.replaceText,
        matchedCount: item.matchedCount, replacedCount: item.targets.length,
      }));
      result = {
        host: "Word", batchId: `word-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`,
        verifyAfterBatch: verify,
        itemCount: normalized.length,
        appliedItemCount: itemResults.filter((entry) => entry.replacedCount > 0).length,
        replaced: applied.length > 0,
        replacedCount: applied.length,
        items: itemResults,
        replacements: applied.map((record) => ({
          itemIndex: record.itemIndex,
          opId: record.opId,
          beforePreview: previewText(record.beforeText, 160),
          after: record.replaceText,
        })),
        verification,
        ok: verification.ok,
        blocksOk: verification.ok && itemResults.every((entry) => entry.replacedCount > 0),
        overlapCheck: overlap,
        revision: { originalMode: revision.originalMode, mode: revision.mode, changed: revision.changed },
        warnings,
        timings: { totalMs: Date.now() - started },
      };
    } catch (error) {
      failure = error;
    } finally {
      if (revision.attemptedChange) revisionRestore = await restoreWordRevisionMode(context, revision);
    }
    if (failure) {
      if (revisionRestore) failure.revisionRestore = revisionRestore;
      throw failure;
    }
    if (revisionRestore) {
      result.revisionRestore = revisionRestore;
      if (!revisionRestore.ok) {
        result.ok = false;
        result.blocksOk = false;
      }
    }
    return result;
  });
}

async function wordReadComments() {
  return Word.run(async (context) => {
    if (!context.document.comments || typeof context.document.comments.load !== "function") {
      return { host: "Word", comments: [], count: 0, warnings: ["Word comments API is unavailable in this Office host."] };
    }
    const comments = context.document.comments;
    comments.load("items");
    await context.sync();
    const items = comments.items || [];
    for (const comment of items) {
      try {
        comment.load(["content", "authorName", "creationDate"]);
      } catch {
        // keep going; comment APIs vary by host
      }
    }
    await context.sync();
    return {
      host: "Word",
      count: items.length,
      comments: items.map((comment, index) => ({
        index,
        content: safeReadWordProperty(comment, "content", [], `comment ${index}.content`),
        authorName: safeReadWordProperty(comment, "authorName", [], `comment ${index}.authorName`),
        creationDate: safeReadWordProperty(comment, "creationDate", [], `comment ${index}.creationDate`),
      })),
      warnings: [],
    };
  });
}

async function wordReadRevisions() {
  return Word.run(async (context) => {
    if (!context.document.revisions || typeof context.document.revisions.load !== "function") {
      return { host: "Word", revisions: [], count: 0, warnings: ["Word revisions API is unavailable in this Office host."] };
    }
    const revisions = context.document.revisions;
    revisions.load("items");
    await context.sync();
    return {
      host: "Word",
      count: revisions.items?.length || 0,
      revisions: (revisions.items || []).map((revision, index) => ({ index, type: revision.type || "", author: revision.author || "" })),
      warnings: [],
    };
  });
}

function normalizeWordTableStyleInput(input = {}) {
  const output = { ...(input || {}) };
  const aliases = [
    ["bandedRows", "styleBandedRows"],
    ["bandedColumns", "styleBandedColumns"],
    ["firstColumn", "styleFirstColumn"],
    ["lastColumn", "styleLastColumn"],
    ["totalRow", "styleTotalRow"],
    ["headerRowRepeatOnNewPage", "repeatHeaderRows"],
  ];
  for (const [from, to] of aliases) {
    if (Object.prototype.hasOwnProperty.call(output, from) && !Object.prototype.hasOwnProperty.call(output, to)) output[to] = output[from];
  }
  if (output.headerRowStyle) {
    output.headerRowFontName ??= output.headerRowStyle.fontName;
    output.headerRowFontSize ??= output.headerRowStyle.fontSize;
    output.headerRowFontColor ??= output.headerRowStyle.fontColor;
    output.headerRowBold ??= output.headerRowStyle.bold;
    output.headerRowHorizontalAlignment ??= output.headerRowStyle.horizontalAlignment || output.headerRowStyle.alignment;
    output.headerRowVerticalAlignment ??= output.headerRowStyle.verticalAlignment;
    output.headerRowShadingColor ??= output.headerRowStyle.shadingColor;
  }
  if (output.bodyRowStyle) {
    output.bodyFontName ??= output.bodyRowStyle.fontName;
    output.bodyFontSize ??= output.bodyRowStyle.fontSize;
    output.bodyFontColor ??= output.bodyRowStyle.fontColor;
    output.bodyBold ??= output.bodyRowStyle.bold;
    output.bodyHorizontalAlignment ??= output.bodyRowStyle.horizontalAlignment || output.bodyRowStyle.alignment;
    output.bodyVerticalAlignment ??= output.bodyRowStyle.verticalAlignment;
  }
  return output;
}

function readTableValues(table, warnings, label) {
  const values = safeReadWordProperty(table, "values", warnings, `${label}.values`);
  return Array.isArray(values) ? values : [];
}

function readWordTableShape(table, warnings, label) {
  const values = readTableValues(table, warnings, label);
  const loadedRowCount = Number(safeReadWordProperty(table, "rowCount", warnings, `${label}.rowCount`) || 0);
  const loadedColumnCount = Number(safeReadWordProperty(table, "columnCount", warnings, `${label}.columnCount`) || 0);
  return {
    rowCount: loadedRowCount || values.length,
    columnCount: loadedColumnCount || Math.max(0, ...values.map((row) => (Array.isArray(row) ? row.length : 0))),
  };
}

function tableCellPreview(values, maxRows = 5, maxColumns = 5) {
  return values.slice(0, maxRows).map((row) => (Array.isArray(row) ? row.slice(0, maxColumns).map((cell) => String(cell ?? "")) : []));
}

function readRangeStyleSnapshot(range, warnings = [], label = "range") {
  const font = range?.font;
  const paragraph = getFirstWordRangeParagraph(range);
  const style = {
    fontName: safeReadWordProperty(font, "name", warnings, `${label}.font.name`),
    fontSize: safeReadWordProperty(font, "size", warnings, `${label}.font.size`),
    fontColor: safeReadWordProperty(font, "color", warnings, `${label}.font.color`),
    bold: safeReadWordProperty(font, "bold", warnings, `${label}.font.bold`),
    horizontalAlignment: safeReadWordProperty(paragraph, "alignment", warnings, `${label}.paragraph.alignment`),
    leftIndent: safeReadWordProperty(paragraph, "leftIndent", warnings, `${label}.paragraph.leftIndent`),
    rightIndent: safeReadWordProperty(paragraph, "rightIndent", warnings, `${label}.paragraph.rightIndent`),
    firstLineIndent: safeReadWordProperty(paragraph, "firstLineIndent", warnings, `${label}.paragraph.firstLineIndent`),
    spaceBefore: safeReadWordProperty(paragraph, "spaceBefore", warnings, `${label}.paragraph.spaceBefore`),
    spaceAfter: safeReadWordProperty(paragraph, "spaceAfter", warnings, `${label}.paragraph.spaceAfter`),
    lineSpacing: safeReadWordProperty(paragraph, "lineSpacing", warnings, `${label}.paragraph.lineSpacing`),
    verticalAlignment: safeReadWordProperty(range, "verticalAlignment", warnings, `${label}.verticalAlignment`),
    shadingColor: safeReadWordProperty(range, "shadingColor", warnings, `${label}.shadingColor`),
  };
  for (const key of Object.keys(style)) {
    if (style[key] === undefined) delete style[key];
  }
  return style;
}

function mergeRangeStyleSnapshots(styles = []) {
  const merged = {};
  for (const style of styles) {
    if (!style) continue;
    for (const [key, value] of Object.entries(style)) {
      if (value !== undefined && value !== null && merged[key] === undefined) merged[key] = value;
    }
  }
  return merged;
}

function normalizeWordBorderType(value) {
  const raw = String(value || "single").trim();
  const map = {
    Single: "single",
    single: "single",
    None: "nil",
    none: "nil",
    Nil: "nil",
    nil: "nil",
    Dotted: "dotted",
    dotted: "dotted",
    Dashed: "dashed",
    dashed: "dashed",
    Double: "double",
    double: "double",
    Thick: "thick",
    thick: "thick",
  };
  return map[raw] || raw.charAt(0).toLowerCase() + raw.slice(1);
}

function normalizeWordBorderColor(value) {
  const raw = String(value || "000000").trim();
  if (!raw || raw.toLowerCase() === "auto") return "auto";
  return raw.replace(/^#/, "").toUpperCase();
}

function wordBorderWidthToSz(value) {
  const numeric = Number(value);
  if (!Number.isFinite(numeric)) return 8;
  if (numeric <= 0) return 0;
  return Math.max(2, Math.round(numeric * 8));
}

function wordBorderSzToWidth(value) {
  const numeric = Number(value);
  if (!Number.isFinite(numeric)) return undefined;
  return numeric / 8;
}

function parseXmlAttributes(text = "") {
  const attrs = {};
  const regex = /([\w:-]+)="([^"]*)"/g;
  let match;
  while ((match = regex.exec(text))) {
    attrs[match[1]] = match[2];
  }
  return attrs;
}

function parseWordTblBorders(ooxml = "", warnings = [], label = "table") {
  if (!ooxml) return { supported: false, source: "ooxml", edges: {}, ooxml: "", warnings: [`${label}.borders: ooxml unavailable`] };
  const match = String(ooxml).match(/<w:tblBorders\b[^>]*>([\s\S]*?)<\/w:tblBorders>/);
  if (!match) {
    return { supported: true, source: "ooxml", edges: {}, ooxml: "", warning: "tblBorders not present" };
  }
  const inner = match[1] || "";
  const edges = {};
  const edgeRegex = /<w:(top|left|bottom|right|insideH|insideV|start|end)\b([^/>]*?)(?:\/>|>[\s\S]*?<\/w:\1>)/g;
  let edgeMatch;
  while ((edgeMatch = edgeRegex.exec(inner))) {
    const attrs = parseXmlAttributes(edgeMatch[2] || "");
    const color = attrs["w:color"] || attrs.color;
    const sz = attrs["w:sz"] || attrs.sz;
    const type = attrs["w:val"] || attrs.val;
    edges[edgeMatch[1]] = {
      type,
      color: color && color !== "auto" ? `#${String(color).replace(/^#/, "").toUpperCase()}` : color,
      width: wordBorderSzToWidth(sz),
      rawSize: sz === undefined ? undefined : Number(sz),
      space: attrs["w:space"] || attrs.space,
    };
  }
  const first = edges.top || edges.left || edges.bottom || edges.right || edges.insideH || edges.insideV || {};
  return {
    supported: true,
    source: "ooxml",
    color: first.color,
    type: first.type,
    width: first.width,
    edges,
    ooxml: match[0],
  };
}

function extractWordTableOoxml(ooxml = "") {
  const text = String(ooxml || "");
  if (!text) return "";
  const direct = text.match(/<w:tbl\b[\s\S]*?<\/w:tbl>/);
  return direct ? direct[0] : text;
}

function extractWordTblBordersOoxml(ooxml = "") {
  const match = String(ooxml || "").match(/<w:tblBorders\b[^>]*>[\s\S]*?<\/w:tblBorders>/);
  return match ? match[0] : "";
}

function requestedWordTableBorders(input = {}) {
  if (!(input.borderColor || input.borderType || typeof input.borderWidth === "number" || input.borders?.ooxml || input.borders?.edges || input.tblBordersOoxml)) return null;
  const borderType = normalizeWordBorderType(input.borderType || input.borders?.type || "single");
  const borderColor = normalizeWordBorderColor(input.borderColor || input.borders?.color || "000000");
  const rawSize = wordBorderWidthToSz(input.borderWidth || input.borders?.width || 1);
  const width = wordBorderSzToWidth(rawSize);
  return {
    type: borderType,
    color: borderColor === "auto" ? "auto" : `#${borderColor}`,
    width,
    rawSize,
    edges: ["top", "left", "bottom", "right", "insideH", "insideV"].reduce((acc, edge) => {
      const source = input.borders?.edges?.[edge] || {};
      const edgeRawSize = source.rawSize ?? (source.width !== undefined ? wordBorderWidthToSz(source.width) : wordBorderWidthToSz(input.borderWidth ?? input.borders?.width ?? width));
      const edgeColor = normalizeWordBorderColor(source.color ?? borderColor);
      acc[edge] = {
        type: normalizeWordBorderType(source.type || borderType),
        color: edgeColor === "auto" ? "auto" : `#${edgeColor}`,
        width: wordBorderSzToWidth(edgeRawSize),
        rawSize: edgeRawSize,
      };
      return acc;
    }, {}),
  };
}

function compareWordTableBorders(requested, actual = {}) {
  if (!requested) return { matched: true, mismatches: [] };
  const mismatches = [];
  const actualEdges = actual.edges || {};
  for (const edge of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
    const req = requested.edges?.[edge];
    const got = actualEdges[edge];
    if (!req) continue;
    if (!got) {
      mismatches.push({ edge, field: "edge", requested: req, actual: null });
      continue;
    }
    if (req.type && got.type && normalizeWordBorderType(req.type) !== normalizeWordBorderType(got.type)) {
      mismatches.push({ edge, field: "type", requested: normalizeWordBorderType(req.type), actual: normalizeWordBorderType(got.type) });
    }
    const reqColor = normalizeWordBorderColor(req.color);
    const gotColor = normalizeWordBorderColor(got.color);
    if (reqColor && gotColor && reqColor !== gotColor) {
      mismatches.push({ edge, field: "color", requested: req.color, actual: got.color });
    }
    if (req.rawSize !== undefined && got.rawSize !== undefined && Number(req.rawSize) !== Number(got.rawSize)) {
      mismatches.push({ edge, field: "rawSize", requested: req.rawSize, actual: got.rawSize });
    }
  }
  return { matched: mismatches.length === 0, mismatches };
}

function buildWordTblBordersOoxml(input = {}) {
  if (input.borders?.ooxml) return input.borders.ooxml;
  if (input.tblBordersOoxml) return input.tblBordersOoxml;
  const sourceEdges = input.borders?.edges || {};
  const edgeNames = ["top", "left", "bottom", "right", "insideH", "insideV"];
  const fallback = {
    type: normalizeWordBorderType(input.borderType || input.borders?.type || "single"),
    color: normalizeWordBorderColor(input.borderColor || input.borders?.color || "000000"),
    rawSize: wordBorderWidthToSz(input.borderWidth || input.borders?.width || 1),
    space: "0",
  };
  const edgeXml = edgeNames.map((edge) => {
    const source = sourceEdges[edge] || {};
    const type = normalizeWordBorderType(source.type ?? fallback.type);
    const color = normalizeWordBorderColor(source.color ?? fallback.color);
    const sz = source.rawSize ?? (source.width !== undefined ? wordBorderWidthToSz(source.width) : wordBorderWidthToSz(input.borderWidth ?? input.borders?.width ?? fallback.rawSize / 8));
    const space = source.space ?? fallback.space;
    return `<w:${edge} w:val="${type}" w:sz="${sz}" w:space="${space}" w:color="${color}"/>`;
  }).join("");
  return `<w:tblBorders>${edgeXml}</w:tblBorders>`;
}

function replaceWordTblBordersOoxml(tableOoxml = "", bordersOoxml = "") {
  const original = String(tableOoxml || "");
  const match = original.match(/<w:tbl\b[\s\S]*?<\/w:tbl>/);
  const tableXml = match ? match[0] : original;
  if (!tableXml || !bordersOoxml) return original;
  let replacedTableXml = tableXml;
  if (/<w:tblBorders\b[^>]*>[\s\S]*?<\/w:tblBorders>/.test(tableXml)) {
    replacedTableXml = tableXml.replace(/<w:tblBorders\b[^>]*>[\s\S]*?<\/w:tblBorders>/, bordersOoxml);
  } else if (/<w:tblPr\b[^>]*>/.test(tableXml)) {
    replacedTableXml = tableXml.replace(/(<w:tblPr\b[^>]*>)/, `$1${bordersOoxml}`);
  }
  if (!match) return replacedTableXml;
  return `${original.slice(0, match.index)}${replacedTableXml}${original.slice(match.index + tableXml.length)}`;
}

function requestWordTableOoxml(table, warnings = [], label = "table") {
  try {
    const range = typeof table?.getRange === "function" ? table.getRange() : null;
    if (!range || typeof range.getOoxml !== "function") {
      warnings.push(`${label}.ooxml: getOoxml unavailable`);
      return null;
    }
    const result = range.getOoxml();
    wordTableOoxmlResults.set(table, result);
    return result;
  } catch (error) {
    warnings.push(`${label}.ooxml: ${formatOfficeError(error)}`);
    return null;
  }
}

function readCachedWordTableOoxml(table) {
  const result = wordTableOoxmlResults.get(table);
  return result?.value || "";
}

function wordOoxmlBoolean(elementXml = "") {
  const attrs = parseXmlAttributes(elementXml);
  const value = attrs["w:val"] ?? attrs.val;
  if (value === undefined) return true;
  return !["0", "false", "off", "no", "nil"].includes(String(value).toLowerCase());
}

function parseWordTableOoxmlMetrics(ooxml = "") {
  const tableXml = extractWordTableOoxml(ooxml);
  if (!tableXml) return {};
  const metrics = {};
  const layout = tableXml.match(/<w:tblLayout\b[^>]*\/?>(?:<\/w:tblLayout>)?/);
  const layoutAttrs = layout ? parseXmlAttributes(layout[0]) : {};
  const layoutType = layoutAttrs["w:type"] ?? layoutAttrs.type;
  if (layoutType) metrics.autoFit = String(layoutType).toLowerCase() === "fixed" ? "fixed" : "window";

  const tableWidth = tableXml.match(/<w:tblW\b[^>]*\/?>(?:<\/w:tblW>)?/);
  if (tableWidth) {
    const attrs = parseXmlAttributes(tableWidth[0]);
    const width = Number(attrs["w:w"] ?? attrs.w);
    const type = attrs["w:type"] ?? attrs.type;
    if (Number.isFinite(width)) {
      metrics.tableWidth = { width, type: type || "dxa", unit: type === "pct" ? "fiftiethsPercent" : "twips" };
    }
  }

  const grid = tableXml.match(/<w:tblGrid\b[^>]*>([\s\S]*?)<\/w:tblGrid>/);
  if (grid) {
    const columnWidths = [];
    const columnRegex = /<w:gridCol\b([^/>]*?)(?:\/>|>)/g;
    let columnIndex = 0;
    let match;
    while ((match = columnRegex.exec(grid[1] || ""))) {
      const attrs = parseXmlAttributes(match[1] || "");
      const width = Number(attrs["w:w"] ?? attrs.w);
      if (Number.isFinite(width)) columnWidths.push({ column: ++columnIndex, width, unit: "twips" });
    }
    if (columnWidths.length) metrics.columnWidths = columnWidths;
  }

  const rowHeights = [];
  const mergedCells = [];
  const rowRegex = /<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g;
  let rowIndex = 0;
  let rowMatch;
  while ((rowMatch = rowRegex.exec(tableXml))) {
    rowIndex += 1;
    const rowXml = rowMatch[0];
    const heightMatch = rowXml.match(/<w:trHeight\b([^/>]*?)(?:\/>|>)/);
    if (heightMatch) {
      const attrs = parseXmlAttributes(heightMatch[1] || "");
      const height = Number(attrs["w:val"] ?? attrs.val);
      if (Number.isFinite(height)) rowHeights.push({ row: rowIndex, height: height / 20, unit: "points", heightRule: attrs["w:hRule"] ?? attrs.hRule ?? "atLeast" });
    }
    const cellRegex = /<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/g;
    let columnIndex = 0;
    let cellMatch;
    while ((cellMatch = cellRegex.exec(rowXml))) {
      const cellXml = cellMatch[0];
      const gridSpanMatch = cellXml.match(/<w:gridSpan\b([^/>]*?)(?:\/>|>)/);
      const spanAttrs = gridSpanMatch ? parseXmlAttributes(gridSpanMatch[1] || "") : {};
      const span = Math.max(1, Number(spanAttrs["w:val"] ?? spanAttrs.val) || 1);
      const vMergeMatch = cellXml.match(/<w:vMerge\b([^/>]*?)(?:\/>|>)/);
      if (span > 1 || vMergeMatch) {
        const merge = { row: rowIndex, column: columnIndex + 1, rowSpan: 1, columnSpan: span };
        const vAttrs = vMergeMatch ? parseXmlAttributes(vMergeMatch[1] || "") : {};
        if ((vAttrs["w:val"] ?? vAttrs.val) === "restart") merge.rowSpan = 2;
        mergedCells.push(merge);
      }
      columnIndex += span;
    }
    const trPr = rowXml.match(/<w:trPr\b[^>]*>[\s\S]*?<\/w:trPr>/)?.[0] || "";
    if (rowIndex === 1) {
      const headerMatch = trPr.match(/<w:tblHeader\b[^>]*\/?>(?:<\/w:tblHeader>)?/);
      if (headerMatch) metrics.repeatHeaderRows = wordOoxmlBoolean(headerMatch[0]);
    }
  }
  if (rowHeights.length) metrics.rowHeights = rowHeights;
  if (mergedCells.length) metrics.mergedCells = mergedCells;
  return metrics;
}

function applyWordTableBordersOoxml(table, input = {}, warnings = [], capability = makeTableCapabilityTracker(), label = "table") {
  if (!(input.borderColor || input.borderType || typeof input.borderWidth === "number" || input.borders?.ooxml || input.borders?.edges || input.tblBordersOoxml)) return false;
  const current = readCachedWordTableOoxml(table);
  const currentTableXml = extractWordTableOoxml(current);
  const beforeTblBordersOoxml = extractWordTblBordersOoxml(currentTableXml);
  if (!current) {
    warnings.push(`${label}.borders: OOXML unavailable; border update skipped`);
    recordTableCapability(capability, "unsupported", "borders");
    return false;
  }
  const bordersOoxml = buildWordTblBordersOoxml(input);
  const requested = requestedWordTableBorders(input);
  const next = replaceWordTblBordersOoxml(current, bordersOoxml);
  if (!next || next === current && !/<w:tblBorders\b/.test(current)) {
    warnings.push(`${label}.borders: unable to inject tblBorders OOXML`);
    recordTableCapability(capability, "unsupported", "borders");
    return false;
  }
  try {
    const range = typeof table.getRange === "function" ? table.getRange() : null;
    if (!range || typeof range.insertOoxml !== "function") {
      warnings.push(`${label}.borders: insertOoxml unavailable`);
      recordTableCapability(capability, "unsupported", "borders");
      return false;
    }
    range.insertOoxml(next, Word.InsertLocation.replace);
    wordTableOoxmlResults.delete(table);
    capability.borderRequest = requested;
    capability.borderAttempt = {
      attempted: true,
      requested,
      beforeTblBordersOoxml,
      requestedTblBordersOoxml: bordersOoxml,
      beforeTableOoxmlPreview: previewText(currentTableXml, 500),
      requestedTableOoxmlPreview: previewText(extractWordTableOoxml(next), 500),
    };
    recordTableCapability(capability, "attemptedButUnverified", "borders");
    return capability.borderAttempt;
  } catch (error) {
    warnings.push(`${label}.borders: ${formatOfficeError(error)}`);
    recordTableCapability(capability, "unsupported", "borders");
    capability.borderRequest = requested;
    capability.borderAttempt = { attempted: false, requested, beforeTblBordersOoxml, requestedTblBordersOoxml: bordersOoxml, error: formatOfficeError(error) };
    return capability.borderAttempt;
  }
}

async function verifyWordTableBorders(context, table, requested, warnings = [], label = "table", attempt = {}) {
  const requestedTblBordersOoxml = attempt.requestedTblBordersOoxml || buildWordTblBordersOoxml({ borders: requested || {} });
  if (!requested) return { matched: true, requested: null, actual: null, mismatches: [], beforeTblBordersOoxml: attempt.beforeTblBordersOoxml || "", requestedTblBordersOoxml: "", afterTblBordersOoxml: "" };
  const result = requestWordTableOoxml(table, warnings, `${label}.verify`);
  if (!result) {
    return { matched: false, requested, actual: null, beforeTblBordersOoxml: attempt.beforeTblBordersOoxml || "", requestedTblBordersOoxml, afterTblBordersOoxml: "", mismatches: [{ field: "ooxml", requested, actual: null, reason: "getOoxml unavailable" }] };
  }
  try {
    await context.sync();
  } catch (error) {
    const message = formatOfficeError(error);
    warnings.push(`${label}.verify.borders: ${message}`);
    return { matched: false, requested, actual: null, beforeTblBordersOoxml: attempt.beforeTblBordersOoxml || "", requestedTblBordersOoxml, afterTblBordersOoxml: "", mismatches: [{ field: "sync", requested, actual: null, reason: message }] };
  }
  const afterOoxml = extractWordTableOoxml(readCachedWordTableOoxml(table));
  const actual = parseWordTblBorders(afterOoxml, warnings, `${label}.verify`);
  const comparison = compareWordTableBorders(requested, actual);
  return {
    requested,
    actual,
    beforeTblBordersOoxml: attempt.beforeTblBordersOoxml || "",
    requestedTblBordersOoxml,
    afterTblBordersOoxml: extractWordTblBordersOoxml(afterOoxml),
    beforeTableOoxmlPreview: attempt.beforeTableOoxmlPreview,
    requestedTableOoxmlPreview: attempt.requestedTableOoxmlPreview,
    afterTableOoxmlPreview: previewText(afterOoxml, 500),
    ...comparison,
  };
}

function readWordTableRowStyleSnapshot(table, rowIndex, values = [], warnings = [], label = "row") {
  const rowRange = getTableRowRange(table, rowIndex, warnings, label);
  const snapshots = [];
  if (rowRange) snapshots.push(readRangeStyleSnapshot(rowRange, warnings, label));
  const columnCount = Array.isArray(values[rowIndex]) ? values[rowIndex].length : Number(safeReadWordProperty(table, "columnCount", [], `${label}.columnCount`) || 0);
  const { ranges } = getWordTableCellRanges(table, rowIndex, columnCount, warnings, label);
  for (const item of ranges) {
    snapshots.push(readRangeStyleSnapshot(item.range, warnings, `${label}.cell ${item.columnIndex}`));
  }
  const merged = mergeRangeStyleSnapshots(snapshots);
  if (!Object.keys(merged).length) {
    warnings.push(`${label}: style unavailable`);
    return { unsupported: true };
  }
  return merged;
}

function summarizeCellDirectFormatting(table, values = [], warnings = [], maxRows = 3, maxColumns = 5) {
  const cells = [];
  for (let rowIndex = 0; rowIndex < Math.min(values.length, maxRows); rowIndex += 1) {
    const row = Array.isArray(values[rowIndex]) ? values[rowIndex] : [];
    for (let columnIndex = 0; columnIndex < Math.min(row.length, maxColumns); columnIndex += 1) {
      const cell = getWordTableCell(table, rowIndex, columnIndex, warnings, `cell ${rowIndex},${columnIndex}`);
      const range = getWordTableCellRange(cell, warnings, `cell ${rowIndex},${columnIndex}`);
      cells.push({
        rowIndex,
        columnIndex,
        previewText: previewText(String(row[columnIndex] ?? ""), 60),
        style: range ? readRangeStyleSnapshot(range, warnings, `cell ${rowIndex},${columnIndex}`) : { unsupported: true },
      });
    }
  }
  if (values.length > maxRows || values.some((row) => Array.isArray(row) && row.length > maxColumns)) {
    warnings.push(`table cell direct formatting summary truncated to ${maxRows}x${maxColumns}.`);
  }
  return cells;
}

function readWordTableStyleSnapshot(table, warnings = [], tableIndex = undefined) {
  const range = (() => {
    try {
      return typeof table?.getRange === "function" ? table.getRange() : null;
    } catch (error) {
      warnings.push(`table ${tableIndex ?? ""}.getRange: ${formatOfficeError(error)}`);
      return null;
    }
  })();
  const font = range?.font;
  const values = readTableValues(table, warnings, `table ${tableIndex}`);
  const headerRowStyle = readWordTableRowStyleSnapshot(table, 0, values, warnings, `table ${tableIndex}.headerRow`);
  const bodyRowStyle = readWordTableRowStyleSnapshot(table, 1, values, warnings, `table ${tableIndex}.bodyRow`);
  const ooxml = readCachedWordTableOoxml(table);
  const ooxmlMetrics = parseWordTableOoxmlMetrics(ooxml);
  const repeatHeaderRows = safeReadWordProperty(table, "repeatHeaderRows", warnings, `table ${tableIndex}.repeatHeaderRows`) ?? ooxmlMetrics.repeatHeaderRows;
  const ooxmlBorders = parseWordTblBorders(ooxml, warnings, `table ${tableIndex}`);
  const apiBorderColor = safeReadWordProperty(table, "borderColor", warnings, `table ${tableIndex}.borderColor`);
  const apiBorderType = safeReadWordProperty(table, "borderType", warnings, `table ${tableIndex}.borderType`);
  const apiBorderWidth = safeReadWordProperty(table, "borderWidth", warnings, `table ${tableIndex}.borderWidth`);
  const borders = ooxmlBorders.supported && Object.keys(ooxmlBorders.edges || {}).length ? ooxmlBorders : {
    supported: false,
    source: "unsupported",
    edges: {},
    color: apiBorderColor,
    type: apiBorderType,
    width: apiBorderWidth,
  };
  const style = {
    tableIndex,
    style: safeReadWordProperty(table, "style", warnings, `table ${tableIndex}.style`),
    styleBuiltIn: safeReadWordProperty(table, "styleBuiltIn", warnings, `table ${tableIndex}.styleBuiltIn`),
    headerRowCount: safeReadWordProperty(table, "headerRowCount", warnings, `table ${tableIndex}.headerRowCount`),
    repeatHeaderRows: repeatHeaderRows === undefined ? "unsupported" : repeatHeaderRows,
    bandedRows: safeReadWordProperty(table, "styleBandedRows", warnings, `table ${tableIndex}.styleBandedRows`),
    bandedColumns: safeReadWordProperty(table, "styleBandedColumns", warnings, `table ${tableIndex}.styleBandedColumns`),
    firstColumn: safeReadWordProperty(table, "styleFirstColumn", warnings, `table ${tableIndex}.styleFirstColumn`),
    lastColumn: safeReadWordProperty(table, "styleLastColumn", warnings, `table ${tableIndex}.styleLastColumn`),
    totalRow: safeReadWordProperty(table, "styleTotalRow", warnings, `table ${tableIndex}.styleTotalRow`),
    alignment: safeReadWordProperty(table, "alignment", warnings, `table ${tableIndex}.alignment`),
    tableAlignment: safeReadWordProperty(table, "alignment", warnings, `table ${tableIndex}.alignment`),
    width: safeReadWordProperty(table, "width", warnings, `table ${tableIndex}.width`),
    tableWidth: safeReadWordProperty(table, "width", warnings, `table ${tableIndex}.width`),
    autoFit: safeReadWordProperty(table, "autoFitBehavior", warnings, `table ${tableIndex}.autoFitBehavior`) ?? ooxmlMetrics.autoFit,
    shadingColor: safeReadWordProperty(table, "shadingColor", warnings, `table ${tableIndex}.shadingColor`),
    fontName: safeReadWordProperty(font, "name", warnings, `table ${tableIndex}.font.name`),
    fontSize: safeReadWordProperty(font, "size", warnings, `table ${tableIndex}.font.size`),
    fontColor: safeReadWordProperty(font, "color", warnings, `table ${tableIndex}.font.color`),
    bold: safeReadWordProperty(font, "bold", warnings, `table ${tableIndex}.font.bold`),
    horizontalAlignment: safeReadWordProperty(table, "alignment", warnings, `table ${tableIndex}.alignment`),
    verticalAlignment: safeReadWordProperty(table, "verticalAlignment", warnings, `table ${tableIndex}.verticalAlignment`),
    cellPadding: safeReadWordProperty(table, "cellPadding", warnings, `table ${tableIndex}.cellPadding`),
    borderColor: borders.color,
    borderType: borders.type,
    borderWidth: borders.width,
    borders,
    rowCount: safeReadWordProperty(table, "rowCount", warnings, `table ${tableIndex}.rowCount`) || values.length,
    columnCount: safeReadWordProperty(table, "columnCount", warnings, `table ${tableIndex}.columnCount`) || Math.max(0, ...values.map((row) => Array.isArray(row) ? row.length : 0)),
    columnWidths: safeReadWordProperty(table, "columnWidths", warnings, `table ${tableIndex}.columnWidths`) || ooxmlMetrics.columnWidths || [],
    rowHeights: safeReadWordProperty(table, "rowHeights", warnings, `table ${tableIndex}.rowHeights`) || ooxmlMetrics.rowHeights || [],
    mergedCells: ooxmlMetrics.mergedCells || [],
    headerRowStyle,
    bodyRowStyle,
    perCellDirectFormattingSummary: summarizeCellDirectFormatting(table, values, warnings),
  };
  style.headerRowFontName = headerRowStyle.fontName;
  style.headerRowFontSize = headerRowStyle.fontSize;
  style.headerRowBold = headerRowStyle.bold;
  style.headerRowFontColor = headerRowStyle.fontColor;
  style.headerRowHorizontalAlignment = headerRowStyle.horizontalAlignment;
  style.headerRowVerticalAlignment = headerRowStyle.verticalAlignment;
  style.headerRowShadingColor = headerRowStyle.shadingColor;
  style.bodyFontName = bodyRowStyle.fontName || style.fontName;
  style.bodyFontSize = bodyRowStyle.fontSize || style.fontSize;
  style.bodyFontColor = bodyRowStyle.fontColor || style.fontColor;
  style.bodyBold = bodyRowStyle.bold;
  style.bodyHorizontalAlignment = bodyRowStyle.horizontalAlignment;
  style.bodyVerticalAlignment = bodyRowStyle.verticalAlignment;
  return style;
}

function applyWordTableStyleSnapshot(table, styleInput = {}, warnings = [], capability = makeTableCapabilityTracker()) {
  const style = normalizeWordTableStyleInput(styleInput);
  return applyWordTableFormatting(table, style, warnings, capability);
}

function definedValue(value) {
  return value !== undefined && value !== null && value !== "" && value !== "unsupported";
}

function setIfDefined(target, key, value) {
  if (definedValue(value)) target[key] = value;
}

function buildCopyableWordTableStyle(style = {}) {
  const output = {};
  setIfDefined(output, "styleBuiltIn", style.styleBuiltIn);
  if (!definedValue(output.styleBuiltIn)) setIfDefined(output, "style", style.style);
  setIfDefined(output, "headerRowCount", style.headerRowCount);
  setIfDefined(output, "alignment", style.alignment || style.tableAlignment);
  setIfDefined(output, "shadingColor", style.shadingColor);
  if (typeof style.bandedRows === "boolean") output.styleBandedRows = style.bandedRows;
  if (typeof style.bandedColumns === "boolean") output.styleBandedColumns = style.bandedColumns;
  if (typeof style.firstColumn === "boolean") output.styleFirstColumn = style.firstColumn;
  if (typeof style.lastColumn === "boolean") output.styleLastColumn = style.lastColumn;
  if (typeof style.totalRow === "boolean") output.styleTotalRow = style.totalRow;
  setIfDefined(output, "fontName", style.fontName);
  setIfDefined(output, "fontSize", style.fontSize);
  setIfDefined(output, "fontColor", style.fontColor);
  if (typeof style.bold === "boolean") output.bold = style.bold;
  const header = style.headerRowStyle || {};
  setIfDefined(output, "headerRowFontName", style.headerRowFontName || header.fontName);
  setIfDefined(output, "headerRowFontSize", style.headerRowFontSize || header.fontSize);
  setIfDefined(output, "headerRowFontColor", style.headerRowFontColor || header.fontColor);
  if (typeof style.headerRowBold === "boolean") output.headerRowBold = style.headerRowBold;
  else if (typeof header.bold === "boolean") output.headerRowBold = header.bold;
  setIfDefined(output, "headerRowHorizontalAlignment", style.headerRowHorizontalAlignment || header.horizontalAlignment || header.alignment);
  setIfDefined(output, "headerRowVerticalAlignment", style.headerRowVerticalAlignment || header.verticalAlignment);
  setIfDefined(output, "headerRowShadingColor", style.headerRowShadingColor || header.shadingColor);
  const body = style.bodyRowStyle || {};
  setIfDefined(output, "bodyFontName", style.bodyFontName || body.fontName);
  setIfDefined(output, "bodyFontSize", style.bodyFontSize || body.fontSize);
  setIfDefined(output, "bodyFontColor", style.bodyFontColor || body.fontColor);
  if (typeof style.bodyBold === "boolean") output.bodyBold = style.bodyBold;
  else if (typeof body.bold === "boolean") output.bodyBold = body.bold;
  setIfDefined(output, "bodyHorizontalAlignment", style.bodyHorizontalAlignment || body.horizontalAlignment || body.alignment);
  setIfDefined(output, "bodyVerticalAlignment", style.bodyVerticalAlignment || body.verticalAlignment);
  if (style.borders?.supported && (style.borders.ooxml || Object.keys(style.borders.edges || {}).length)) {
    output.borders = style.borders;
    setIfDefined(output, "borderColor", style.borders.color || style.borderColor);
    setIfDefined(output, "borderType", style.borders.type || style.borderType);
    setIfDefined(output, "borderWidth", style.borders.width || style.borderWidth);
  }
  return output;
}

function wordTableCopyDiagnostics(input = {}, data = {}) {
  return {
    sourceTableIndex: data.sourceTableIndex ?? input.sourceTableIndex ?? input.tableIndex ?? null,
    targetTableIndexes: data.targetTableIndexes || input.targetTableIndexes || input.tableIndexes || [],
    selection: data.selection || null,
    tableCount: data.tableCount ?? null,
    step: data.step || "",
    steps: data.steps || [],
    warnings: data.warnings || [],
  };
}

async function loadWordTables(context, warnings = []) {
  const tables = context.document.body.tables;
  if (!tables || typeof tables.load !== "function") {
    return { tables: [], warnings: ["Word table collection API is unavailable in this Office host."] };
  }
  tables.load("items");
  await context.sync();
  return { tables: tables.items || [], warnings };
}

function wordTableTargetNotFoundError(tableIndex, tableCount) {
  return wordBatchError(
    "WORD_TABLE_TARGET_NOT_FOUND",
    `Word table ${tableIndex} was not found after re-resolving table targets for border verification.`,
    { tableIndex, tableCount },
  );
}

// Border verification must run against the table proxy re-resolved after the write.
// Never fall back to the pre-write proxy: once the table collection changed, that proxy is
// stale and verifying against it would report borders the host no longer holds.
// Only reload the table collection when this run actually asked for border verification.
async function verifyWordTableBorderResults(context, results, warnings = []) {
  const pending = results.filter((result) => result.borderVerification?.requested);
  if (!pending.length) return;
  const refreshed = await loadWordTables(context, warnings);
  const tables = refreshed.tables || [];
  for (const result of pending) {
    const table = tables[result.tableIndex];
    if (!table) throw wordTableTargetNotFoundError(result.tableIndex, tables.length);
    const verification = await verifyWordTableBorders(context, table, result.borderVerification.requested, warnings, `table ${result.tableIndex}`, result.borderVerification.attempt);
    result.borderVerification = verification;
    if (verification.matched) {
      result.applied = [...new Set([...(result.applied || []), "borders"])];
      result.attemptedButUnverified = (result.attemptedButUnverified || []).filter((item) => item !== "borders");
      result.ok = true;
    } else {
      result.applied = (result.applied || []).filter((item) => item !== "borders");
      result.attemptedButUnverified = [...new Set([...(result.attemptedButUnverified || []), "borders"])];
      result.mismatch = true;
      result.ok = (result.applied || []).length > 0;
    }
  }
}

function collectWordTableRangesForLoad(table, tableIndex, includeStyle = false, warnings = []) {
  const ranges = [];
  if (!includeStyle) return ranges;
  try {
    const tableRange = typeof table.getRange === "function" ? table.getRange() : null;
    if (tableRange) ranges.push({ label: `table ${tableIndex}`, range: tableRange });
  } catch (error) {
    warnings.push(`table ${tableIndex}.getRange: ${formatOfficeError(error)}`);
  }
  for (const [rowIndex, label] of [[0, "headerRow"], [1, "bodyRow"]]) {
    const range = getTableRowRange(table, rowIndex, warnings, `table ${tableIndex}.${label}`);
    if (range) ranges.push({ label: `table ${tableIndex}.${label}`, range });
    let columnCount = 0;
    try {
      columnCount = Number(table?.columnCount || 0);
    } catch {
      columnCount = 0;
    }
    if (columnCount > 0) {
      const cellRanges = getWordTableCellRanges(table, rowIndex, columnCount, warnings, `table ${tableIndex}.${label}`);
      for (const item of cellRanges.ranges) {
        ranges.push({ label: `table ${tableIndex}.${label}.cell ${item.columnIndex}`, range: item.range });
      }
    }
  }
  return ranges;
}

async function loadWordTableForRead(context, table, tableIndex, includeStyle = false, warnings = []) {
  const stableProps = ["rowCount", "columnCount", "values"];
  const optionalProps = [
    "style",
    "styleBuiltIn",
    "headerRowCount",
    "styleBandedRows",
    "styleBandedColumns",
    "styleFirstColumn",
    "styleLastColumn",
    "styleTotalRow",
    "alignment",
    "width",
    "shadingColor",
  ];
  try {
    table.load(stableProps);
    await context.sync();
  } catch (error) {
    warnings.push(`table ${tableIndex}.load stable properties: ${formatOfficeError(error)}`);
  }
  if (includeStyle) {
    try {
      table.load(optionalProps);
      await context.sync();
    } catch (error) {
      warnings.push(`table ${tableIndex}.load optional properties: ${formatOfficeError(error)}`);
      // Retry individually. One unsupported Word property must not hide the
      // other table fields that this host can actually expose.
      for (const property of optionalProps) {
        try {
          table.load(property);
          await context.sync();
        } catch (propertyError) {
          warnings.push(`table ${tableIndex}.${property}: ${formatOfficeError(propertyError)}`);
        }
      }
    }
  }
  if (includeStyle) {
    try {
      getTableRows(table, warnings, `table ${tableIndex}`);
      requestWordTableOoxml(table, warnings, `table ${tableIndex}`);
    } catch {
      // warnings are collected by getTableRows
    }
  }
  const ranges = collectWordTableRangesForLoad(table, tableIndex, includeStyle, warnings);
  for (const { label, range } of ranges) {
    try {
      // Word paragraph alignment belongs to Word.Paragraph, not Word.Range.
      // Loading range.alignment makes the whole batch fail on hosts that reject
      // that optional property, so keep the range load to stable properties and
      // load range.paragraphs separately below.
      range.load(["text"]);
      range.font?.load?.(["name", "size", "color", "bold"]);
    } catch (error) {
      warnings.push(`${label}.load: ${formatOfficeError(error)}`);
    }
  }
  return ranges;
}

async function loadWordTableFormatProperties(context, tables = [], warnings = []) {
  for (const item of tables) {
    const table = item?.table || item;
    const tableIndex = item?.tableIndex ?? "";
    if (!table) continue;
    try {
      table.load(["rowCount", "columnCount", "values"]);
      getTableRows(table, warnings, `table ${tableIndex}`);
      requestWordTableOoxml(table, warnings, `table ${tableIndex}`);
    } catch (error) {
      warnings.push(`table ${tableIndex}.load format properties: ${formatOfficeError(error)}`);
    }
  }
  try {
    await context.sync();
  } catch (error) {
    warnings.push(`sync table format properties: ${formatOfficeError(error)}`);
  }
}

async function getWordTableByIndex(context, tableIndex, warnings = []) {
  const { tables, warnings: tableWarnings } = await loadWordTables(context, warnings);
  const index = Math.max(0, Math.floor(Number(tableIndex || 0)));
  const table = tables[index];
  if (!table) tableWarnings.push(`No Word table found at tableIndex ${index}.`);
  return { table, tableIndex: index, tables, warnings: tableWarnings };
}

async function getWordTableTarget(context, input, warnings) {
  let table;
  let tableIndex = null;
  const target = input.target || "First";
  if (target === "tableIndex" || target === "TableIndex" || input.tableIndex !== undefined && input.tableIndex !== null) {
    const result = await getWordTableByIndex(context, input.tableIndex || 0, warnings);
    return { table: result.table, tableIndex: result.tableIndex, tables: result.tables };
  }
  const { tables } = await loadWordTables(context, warnings);
  if (target === "Selection") {
    const diagnostics = await readWordSelectionTableDiagnostics(context, tables, warnings);
    if (diagnostics.tableIndex !== null && diagnostics.tableIndex !== undefined) {
      tableIndex = diagnostics.tableIndex;
      table = tables[tableIndex] || null;
    }
  }
  if (!table && tables.length && !input.selectionOnly) {
    table = tables[0];
    tableIndex = 0;
  }
  if (tableIndex === null && table && tables.length) {
    tableIndex = tables.indexOf(table);
    if (tableIndex < 0) tableIndex = target === "Selection" ? null : 0;
  }
  if (!table) warnings.push("No Word table found in selection or document body.");
  return { table, tableIndex, tables };
}

function tablePreviewNeedle(values = []) {
  return values.flat().map((cell) => String(cell ?? "").trim()).filter(Boolean).slice(0, 8).join("\n");
}

async function readWordSelectionTableDiagnostics(context, tables, warnings = []) {
  const diagnostics = {
    selectionText: "",
    selectionPreview: "",
    isInTable: false,
    tableIndex: null,
    nearestTableIndex: null,
    method: "none",
    warnings: [],
  };
  let selection;
  try {
    selection = context.document.getSelection();
    selection.load("text");
    await context.sync();
    diagnostics.selectionText = selection.text || "";
    diagnostics.selectionPreview = previewText(selection.text || "", 120);
  } catch (error) {
    diagnostics.warnings.push(`selection.text: ${formatOfficeError(error)}`);
  }
  let parentTable = null;
  try {
    parentTable = selection?.parentTable || null;
    if (parentTable) {
      parentTable.load(["values", "rowCount", "columnCount"]);
      await context.sync();
      const parentValues = readTableValues(parentTable, diagnostics.warnings, "selection.parentTable");
      const parentNeedle = tablePreviewNeedle(parentValues);
      let index = tables.indexOf(parentTable);
      if (index < 0 && parentNeedle) {
        for (let tableIndex = 0; tableIndex < tables.length; tableIndex += 1) {
          try {
            tables[tableIndex].load("values");
          } catch (error) {
            diagnostics.warnings.push(`table ${tableIndex}.values.load: ${formatOfficeError(error)}`);
          }
        }
        try {
          await context.sync();
        } catch (error) {
          diagnostics.warnings.push(`table values sync: ${formatOfficeError(error)}`);
        }
        index = tables.findIndex((table) => {
          const flat = tablePreviewNeedle(readTableValues(table, diagnostics.warnings, `table ${table.tableIndex ?? ""}`));
          return flat && (flat.includes(parentNeedle) || parentNeedle.includes(flat.slice(0, Math.min(flat.length, 80))));
        });
      }
      if (index >= 0) {
        diagnostics.isInTable = true;
        diagnostics.tableIndex = index;
        diagnostics.nearestTableIndex = index;
        diagnostics.method = "parentTable";
        return diagnostics;
      }
    }
  } catch (error) {
    diagnostics.warnings.push(`selection.parentTable: ${formatOfficeError(error)}`);
  }
  const needle = String(diagnostics.selectionText || "").trim();
  if (needle) {
    for (let index = 0; index < tables.length; index += 1) {
      const table = tables[index];
      try {
        table.load("values");
      } catch (error) {
        diagnostics.warnings.push(`table ${index}.values.load: ${formatOfficeError(error)}`);
      }
    }
    try {
      await context.sync();
    } catch (error) {
      diagnostics.warnings.push(`table values sync: ${formatOfficeError(error)}`);
    }
    for (let index = 0; index < tables.length; index += 1) {
      const flat = readTableValues(tables[index], diagnostics.warnings, `table ${index}`).flat().map((cell) => String(cell ?? "")).join("\n");
      if (flat && (flat.includes(needle) || needle.includes(flat.slice(0, Math.min(flat.length, 30))))) {
        diagnostics.isInTable = true;
        diagnostics.tableIndex = index;
        diagnostics.nearestTableIndex = index;
        diagnostics.method = "textMatch";
        return diagnostics;
      }
    }
  }
  diagnostics.nearestTableIndex = tables.length ? 0 : null;
  warnings.push(...diagnostics.warnings);
  return diagnostics;
}

function tableSelectionError(selection, message = "The current Word selection is not inside a table.") {
  return {
    code: "SELECTION_TABLE_NOT_FOUND",
    message,
    details: {
      selectionPreview: selection?.selectionPreview || "",
      isInTable: Boolean(selection?.isInTable),
      tableIndex: selection?.tableIndex ?? null,
      nearestTableIndex: selection?.nearestTableIndex ?? null,
      method: selection?.method || "none",
      warnings: selection?.warnings || [],
    },
  };
}

async function resolveWordTableTargets(context, input = {}, warnings = []) {
  const target = input.target || "All";
  const { tables } = await loadWordTables(context, warnings);
  if (!tables.length) return { tables: [], targets: [], excludedTableIndexes: [], targetTableIndexes: [], selection: null };
  if (target === "All") {
    const targets = tables.map((table, index) => ({ table, tableIndex: index }));
    return { tables, targets, excludedTableIndexes: [], targetTableIndexes: targets.map((item) => item.tableIndex), selection: null };
  }
  if (target === "tableIndex" || target === "TableIndex" || Object.prototype.hasOwnProperty.call(input, "tableIndex")) {
    const index = Math.max(0, Math.floor(Number(input.tableIndex || 0)));
    const targets = tables[index] ? [{ table: tables[index], tableIndex: index }] : [];
    return { tables, targets, excludedTableIndexes: [], targetTableIndexes: targets.map((item) => item.tableIndex), selection: null };
  }
  if (target === "tableIndexes" || target === "TableIndexes" || Array.isArray(input.tableIndexes)) {
    const indexes = Array.isArray(input.tableIndexes) ? input.tableIndexes : [];
    const targets = indexes.map((item) => Math.max(0, Math.floor(Number(item)))).filter((index, pos, arr) => arr.indexOf(index) === pos && tables[index]).map((index) => ({ table: tables[index], tableIndex: index }));
    return { tables, targets, excludedTableIndexes: [], targetTableIndexes: targets.map((item) => item.tableIndex), selection: null };
  }
  if (target === "ExceptSelection") {
    const selection = await readWordSelectionTableDiagnostics(context, tables, warnings);
    const excluded = selection.tableIndex !== null && selection.tableIndex !== undefined ? [selection.tableIndex] : [];
    const targets = tables.map((table, index) => ({ table, tableIndex: index })).filter((item) => !excluded.includes(item.tableIndex));
    const error = !excluded.length ? tableSelectionError(selection) : null;
    if (!excluded.length) warnings.push("ExceptSelection could not identify a selected table; no table was excluded.");
    return { tables, targets: error ? [] : targets, excludedTableIndexes: excluded, targetTableIndexes: error ? [] : targets.map((item) => item.tableIndex), selection, error };
  }
  warnings.push(`Unsupported table target: ${target}`);
  return { tables, targets: [], excludedTableIndexes: [], targetTableIndexes: [], selection: null };
}

async function wordReadTableStyle(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const target = input.target || (input.tableIndex !== undefined && input.tableIndex !== null ? "tableIndex" : "Selection");
    const targetInput = {
      target,
      selectionOnly: input.selectionOnly === undefined ? target === "Selection" : Boolean(input.selectionOnly),
    };
    if (input.tableIndex !== undefined && input.tableIndex !== null) targetInput.tableIndex = input.tableIndex;
    const { table, tableIndex } = await getWordTableTarget(context, targetInput, warnings);
    if (!table) {
      return { host: "Word", found: false, tableIndex: tableIndex ?? null, style: {}, warnings };
    }
    const ranges = await loadWordTableForRead(context, table, tableIndex ?? 0, true, warnings);
    await context.sync();
    await loadWordRangeParagraphProperties(context, ranges, warnings);
    const style = readWordTableStyleSnapshot(table, warnings, tableIndex ?? 0);
    return { host: "Word", found: true, tableIndex: tableIndex ?? 0, style, warnings };
  });
}

async function wordReadTables(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const { tables, warnings: tableWarnings } = await loadWordTables(context, warnings);
    const maxTables = Math.max(1, Math.floor(input.maxTables || 20));
    const maxRows = Math.max(1, Math.floor(input.maxRows || 5));
    const maxColumns = Math.max(1, Math.floor(input.maxColumns || 5));
    const includeStyles = Boolean(input.includeStyles);
    const limit = Math.min(tables.length, maxTables);
    const loadedRanges = [];
    for (let tableIndex = 0; tableIndex < limit; tableIndex += 1) {
      loadedRanges.push(...await loadWordTableForRead(context, tables[tableIndex], tableIndex, includeStyles, tableWarnings));
    }
    await context.sync();
    if (includeStyles) await loadWordRangeParagraphProperties(context, loadedRanges, tableWarnings);
    const output = [];
    for (let tableIndex = 0; tableIndex < limit; tableIndex += 1) {
      const table = tables[tableIndex];
      const values = readTableValues(table, tableWarnings, `table ${tableIndex}`);
      const shape = readWordTableShape(table, tableWarnings, `table ${tableIndex}`);
      const item = {
        tableIndex,
        index: tableIndex,
        ...shape,
        preview: tableCellPreview(values, maxRows, maxColumns),
        cellPreview: tableCellPreview(values, maxRows, maxColumns),
        values: input.includeValues ? values : undefined,
        truncated: values.length > maxRows || values.some((row) => Array.isArray(row) && row.length > maxColumns),
        maxRows,
        maxColumns,
      };
      if (includeStyles) item.style = readWordTableStyleSnapshot(table, tableWarnings, tableIndex);
      output.push(item);
    }
    return {
      host: "Word",
      count: tables.length,
      returnedCount: output.length,
      tables: output,
      warnings: tableWarnings,
    };
  });
}

async function resolveWordTableSyncAnchor(context, anchorTag, warnings = []) {
  const controls = context.document.contentControls.getByTag(anchorTag);
  controls.load("items/tag,items/title,items/id");
  await context.sync();
  if (!controls.items.length) {
    throw new Error(`Word table sync anchor was not found: ${anchorTag}`);
  }
  if (controls.items.length > 1) {
    throw new Error(`Word table sync anchor is not unique: ${anchorTag}`);
  }
  const control = controls.items[0];
  const range = control.getRange();
  const tables = range.tables;
  tables.load("items");
  await context.sync();
  if (!tables.items.length) {
    throw new Error(`Word table sync anchor does not contain a table: ${anchorTag}`);
  }
  return { table: tables.items[0], control };
}

async function wordEnsureTableSyncAnchor(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const tableIndex = Math.max(0, Math.floor(Number(input.tableIndex)));
    const { tables } = await loadWordTables(context, warnings);
    const table = tables[tableIndex];
    if (!table) throw new Error(`Word table ${tableIndex} was not found.`);

    const anchorTag = String(input.anchorTag || `oc-sync-${crypto.randomUUID()}`).trim();
    const existing = context.document.contentControls.getByTag(anchorTag);
    existing.load("items/tag,items/title,items/id");
    await context.sync();
    if (existing.items.length) {
      const resolved = await resolveWordTableSyncAnchor(context, anchorTag, warnings);
      await loadWordTableForRead(context, resolved.table, tableIndex, false, warnings);
      const shape = readWordTableShape(resolved.table, warnings, "syncTable");
      return {
        host: "Word",
        anchorTag,
        anchorTitle: existing.items[0].title || "",
        anchorId: existing.items[0].id || null,
        reused: true,
        tableIndex,
        ...shape,
        warnings,
      };
    }

    const range = table.getRange();
    const control = range.insertContentControl(Word.ContentControlType.richText || "RichText");
    control.tag = anchorTag;
    control.title = `Connector Suite DSH sync ${anchorTag}`;
    control.load(["tag", "title", "id"]);
    table.load(["rowCount", "columnCount"]);
    await context.sync();
    return {
      host: "Word",
      anchorTag: control.tag,
      anchorTitle: control.title,
      anchorId: control.id || null,
      reused: false,
      tableIndex,
      rowCount: table.rowCount,
      columnCount: table.columnCount,
      warnings,
    };
  });
}

async function wordResolveTableSyncAnchor(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const { table, control } = await resolveWordTableSyncAnchor(context, input.anchorTag, warnings);
    await loadWordTableForRead(context, table, 0, false, warnings);
    const shape = readWordTableShape(table, warnings, "syncTable");
    return {
      host: "Word",
      found: true,
      anchorTag: control.tag || input.anchorTag,
      anchorTitle: control.title || "",
      anchorId: control.id || null,
      ...shape,
      values: input.includeValues ? readTableValues(table, warnings, "syncTable") : undefined,
      warnings,
    };
  });
}

async function wordFormatTables(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const { targets, tables, excludedTableIndexes, targetTableIndexes, selection, error } = await resolveWordTableTargets(context, input || {}, warnings);
    if (error) {
      return {
        host: "Word",
        formatted: false,
        matchedCount: 0,
        changedCount: 0,
        tableCount: tables.length,
        excludedTableIndexes,
        targetTableIndexes,
        selection,
        tables: [],
        error,
        warnings,
      };
    }
    await loadWordTableFormatProperties(context, targets, warnings);
    const styleInput = normalizeWordTableStyleInput(input || {});
    const results = [];
    for (const target of targets) {
      const before = { tableIndex: target.tableIndex };
      try {
        const capability = makeTableCapabilityTracker();
        applyWordTableStyleSnapshot(target.table, {
          ...styleInput,
          rowCount: safeReadWordProperty(target.table, "rowCount", warnings, `table ${target.tableIndex}.rowCount`),
          columnCount: safeReadWordProperty(target.table, "columnCount", warnings, `table ${target.tableIndex}.columnCount`),
        }, warnings, capability);
        results.push({
          tableIndex: target.tableIndex,
          ok: capability.applied.length > 0 || capability.attemptedButUnverified.length > 0,
          before,
          applied: capability.applied,
          unsupported: capability.unsupported,
          attemptedButUnverified: capability.attemptedButUnverified,
          borderVerification: capability.borderRequest ? { requested: capability.borderRequest, matched: false, pending: true, attempt: capability.borderAttempt } : undefined,
        });
      } catch (error) {
        results.push({ tableIndex: target.tableIndex, ok: false, error: formatOfficeError(error), before, applied: [], unsupported: [], attemptedButUnverified: [] });
      }
    }
    if (input.selectTable && targets[0]?.table && typeof targets[0].table.select === "function") targets[0].table.select();
    await context.sync();
    await verifyWordTableBorderResults(context, results, warnings);
    return {
      host: "Word",
      formatted: results.some((item) => item.ok),
      matchedCount: targets.length,
      changedCount: results.filter((item) => item.ok).length,
      tableCount: tables.length,
      excludedTableIndexes,
      targetTableIndexes,
      selection,
      tables: results,
      applied: [...new Set(results.flatMap((item) => item.applied || []))],
      unsupported: [...new Set(results.flatMap((item) => item.unsupported || []))],
      attemptedButUnverified: [...new Set(results.flatMap((item) => item.attemptedButUnverified || []))],
      borderResults: results.filter((item) => item.borderVerification).map((item) => ({ tableIndex: item.tableIndex, ...item.borderVerification })),
      mismatches: results.filter((item) => item.mismatch).map((item) => ({ tableIndex: item.tableIndex, borderVerification: item.borderVerification })),
      warnings,
    };
  });
}

async function wordCopyTableStyle(input = {}) {
  try {
    return await Word.run(async (context) => {
    const warnings = [];
    const steps = [];
    const sourceInput = input.source === "tableIndex" || Object.prototype.hasOwnProperty.call(input, "sourceTableIndex")
      ? { target: "tableIndex", tableIndex: input.sourceTableIndex ?? input.tableIndex ?? 0 }
      : { target: "Selection", selectionOnly: true };
    let sourceResult;
    try {
      sourceResult = await getWordTableTarget(context, sourceInput, warnings);
      steps.push({ step: "resolveSource", ok: true, sourceTableIndex: sourceResult.tableIndex ?? null });
    } catch (error) {
      const message = formatOfficeError(error);
      steps.push({ step: "resolveSource", ok: false, error: message });
      return {
        host: "Word",
        copied: false,
        sourceFound: false,
        matchedCount: 0,
        changedCount: 0,
        diagnostics: wordTableCopyDiagnostics(input, { step: "resolveSource", steps, warnings }),
        error: { code: "WORD_TABLE_COPY_SOURCE_FAILED", message, details: wordTableCopyDiagnostics(input, { step: "resolveSource", steps, warnings }) },
        warnings,
      };
    }
    const sourceTable = sourceResult.table;
    const sourceTableIndex = sourceResult.tableIndex ?? null;
    if (!sourceTable) {
      const selection = input.source === "tableIndex" ? null : await readWordSelectionTableDiagnostics(context, sourceResult.tables || [], warnings);
      return {
        host: "Word",
        copied: false,
        sourceFound: false,
        matchedCount: 0,
        changedCount: 0,
        selection,
        diagnostics: wordTableCopyDiagnostics(input, { sourceTableIndex, selection, tableCount: sourceResult.tables?.length || 0, step: "resolveSource", steps, warnings }),
        error: tableSelectionError(selection, "The source Word selection is not inside a table."),
        warnings,
      };
    }
    try {
      await loadWordTableForRead(context, sourceTable, sourceTableIndex ?? 0, true, warnings);
      await context.sync();
      steps.push({ step: "loadSourceStyle", ok: true, sourceTableIndex });
    } catch (error) {
      const message = formatOfficeError(error);
      steps.push({ step: "loadSourceStyle", ok: false, error: message, sourceTableIndex });
      return {
        host: "Word",
        copied: false,
        sourceFound: true,
        sourceTableIndex,
        matchedCount: 0,
        changedCount: 0,
        diagnostics: wordTableCopyDiagnostics(input, { sourceTableIndex, tableCount: sourceResult.tables?.length || 0, step: "loadSourceStyle", steps, warnings }),
        error: { code: "WORD_TABLE_COPY_SOURCE_STYLE_FAILED", message, details: wordTableCopyDiagnostics(input, { sourceTableIndex, tableCount: sourceResult.tables?.length || 0, step: "loadSourceStyle", steps, warnings }) },
        warnings,
      };
    }
    const sourceStyle = readWordTableStyleSnapshot(sourceTable, warnings, sourceTableIndex ?? 0);
    const copyStyle = buildCopyableWordTableStyle(sourceStyle);
    steps.push({ step: "buildCopyStyle", ok: true, copiedKeys: Object.keys(copyStyle) });
    const targetInput = { ...(input || {}), target: input.target || "ExceptSelection" };
    if (input.target === "tableIndexes" || Array.isArray(input.targetTableIndexes)) targetInput.tableIndexes = input.targetTableIndexes || input.tableIndexes || [];
    let resolvedTargets;
    try {
      resolvedTargets = await resolveWordTableTargets(context, targetInput, warnings);
      steps.push({ step: "resolveTargets", ok: true, targetTableIndexes: resolvedTargets.targetTableIndexes || [], tableCount: resolvedTargets.tables?.length || 0 });
    } catch (error) {
      const message = formatOfficeError(error);
      steps.push({ step: "resolveTargets", ok: false, error: message });
      return {
        host: "Word",
        copied: false,
        sourceFound: true,
        sourceTableIndex,
        sourceStyle,
        copyStyle,
        matchedCount: 0,
        changedCount: 0,
        diagnostics: wordTableCopyDiagnostics(input, { sourceTableIndex, step: "resolveTargets", steps, warnings }),
        error: { code: "WORD_TABLE_COPY_TARGET_RESOLVE_FAILED", message, details: wordTableCopyDiagnostics(input, { sourceTableIndex, step: "resolveTargets", steps, warnings }) },
        warnings,
      };
    }
    const { targets, tables, excludedTableIndexes, targetTableIndexes, selection, error } = resolvedTargets;
    if (error) {
      return {
        host: "Word",
        copied: false,
        sourceFound: true,
        sourceTableIndex,
        sourceStyle,
        target: targetInput.target,
        tableCount: tables.length,
        matchedCount: 0,
        changedCount: 0,
        excludedTableIndexes,
        targetTableIndexes,
        selection,
        tables: [],
        diagnostics: wordTableCopyDiagnostics(input, { sourceTableIndex, targetTableIndexes, selection, tableCount: tables.length, step: "resolveTargets", steps, warnings }),
        error,
        warnings,
      };
    }
    await loadWordTableFormatProperties(context, targets, warnings);
    const results = [];
    for (const target of targets) {
      if (sourceTableIndex !== null && target.tableIndex === sourceTableIndex && targetInput.target !== "All") continue;
      try {
        const capability = makeTableCapabilityTracker();
        applyWordTableStyleSnapshot(target.table, {
          ...copyStyle,
          rowCount: safeReadWordProperty(target.table, "rowCount", warnings, `table ${target.tableIndex}.rowCount`),
          columnCount: safeReadWordProperty(target.table, "columnCount", warnings, `table ${target.tableIndex}.columnCount`),
        }, warnings, capability);
        await context.sync();
        steps.push({ step: "applyTargetStyle", ok: true, tableIndex: target.tableIndex, applied: capability.applied, unsupported: capability.unsupported, attemptedButUnverified: capability.attemptedButUnverified });
        results.push({
          tableIndex: target.tableIndex,
          ok: capability.applied.length > 0 || capability.attemptedButUnverified.length > 0,
          appliedStyleFrom: sourceTableIndex,
          applied: capability.applied,
          unsupported: capability.unsupported,
          attemptedButUnverified: capability.attemptedButUnverified,
          borderVerification: capability.borderRequest ? { requested: capability.borderRequest, matched: false, pending: true, attempt: capability.borderAttempt } : undefined,
        });
      } catch (error) {
        const message = formatOfficeError(error);
        steps.push({ step: "applyTargetStyle", ok: false, tableIndex: target.tableIndex, error: message });
        results.push({ tableIndex: target.tableIndex, ok: false, error: message, errorCode: error?.code || "WORD_TABLE_COPY_TARGET_FAILED", appliedStyleFrom: sourceTableIndex, applied: [], unsupported: [], attemptedButUnverified: [] });
      }
    }
    await verifyWordTableBorderResults(context, results, warnings);
    return {
      host: "Word",
      copied: results.some((item) => item.ok),
      sourceFound: true,
      sourceTableIndex,
      sourceStyle,
      copyStyle,
      target: targetInput.target,
      tableCount: tables.length,
      matchedCount: results.length,
      changedCount: results.filter((item) => item.ok).length,
      excludedTableIndexes,
      targetTableIndexes,
      selection,
      tables: results,
      applied: [...new Set(results.flatMap((item) => item.applied || []))],
      unsupported: [...new Set(results.flatMap((item) => item.unsupported || []))],
      attemptedButUnverified: [...new Set(results.flatMap((item) => item.attemptedButUnverified || []))],
      borderResults: results.filter((item) => item.borderVerification).map((item) => ({ tableIndex: item.tableIndex, ...item.borderVerification })),
      mismatches: results.filter((item) => item.mismatch).map((item) => ({ tableIndex: item.tableIndex, borderVerification: item.borderVerification })),
      diagnostics: wordTableCopyDiagnostics(input, { sourceTableIndex, targetTableIndexes, selection, tableCount: tables.length, step: "complete", steps, warnings }),
      warnings,
    };
  });
  } catch (error) {
    const message = formatOfficeError(error);
    const diagnostics = wordTableCopyDiagnostics(input, { step: "wordRun", warnings: [] });
    return {
      host: "Word",
      copied: false,
      sourceFound: false,
      matchedCount: 0,
      changedCount: 0,
      diagnostics,
      error: { code: error?.code || "WORD_TABLE_COPY_FAILED", message, details: diagnostics },
      warnings: [message],
    };
  }
}

function wordTableValuesHaveContent(values = []) {
  return values.some((row) => Array.isArray(row) && row.some((cell) => String(cell ?? "").trim() !== ""));
}

function insertedTableMarker() {
  const random = globalThis.crypto?.randomUUID ? globalThis.crypto.randomUUID() : `${Date.now()}-${Math.random()}`;
  return `__OC_INSERTED_TABLE_${random}__`;
}

async function findWordTableIndexByMarker(context, marker, warnings = []) {
  const { tables } = await loadWordTables(context, warnings);
  for (let index = 0; index < tables.length; index += 1) {
    try {
      tables[index].load("values");
    } catch (error) {
      warnings.push(`insert marker table ${index}.values.load: ${formatOfficeError(error)}`);
    }
  }
  try {
    await context.sync();
  } catch (error) {
    warnings.push(`insert marker table values sync: ${formatOfficeError(error)}`);
  }
  for (let index = 0; index < tables.length; index += 1) {
    const values = readTableValues(tables[index], warnings, `insert marker table ${index}`);
    if (values.some((row) => Array.isArray(row) && row.some((cell) => String(cell ?? "").includes(marker)))) {
      return { table: tables[index], tableIndex: index, tables };
    }
  }
  return { table: null, tableIndex: null, tables };
}

async function wordInsertTableAttempt(input, insertLocation, values, warnings = []) {
  return Word.run(async (context) => {
    const rowCount = Math.max(1, Math.floor(input.rowCount || 1));
    const columnCount = Math.max(1, Math.floor(input.columnCount || 1));
    const marker = input.detectInsertedTable ? insertedTableMarker() : "";
    let table;
    if ((insertLocation === Word.InsertLocation.end || insertLocation === "End") && context.document.body && typeof context.document.body.insertTable === "function") {
      table = context.document.body.insertTable(rowCount, columnCount, Word.InsertLocation.end || "End");
    } else {
      const range = context.document.getSelection();
      if (typeof range.insertTable !== "function") {
        throw new Error("Word table insertion API is unavailable in this Office host. Please update Office or use a newer Word API requirement set.");
      }
      table = range.insertTable(rowCount, columnCount, insertLocation);
    }
    const capability = makeTableCapabilityTracker();
    applyWordTableFormatting(table, { ...(input || {}), rowCount, columnCount }, warnings, capability);
    if (table && typeof table.select === "function") table.select();
    await context.sync();

    let markerInfo = { table: null, tableIndex: null, tables: [] };
    if (marker) {
      const markerValues = values.map((row) => [...row]);
      markerValues[0][0] = marker;
      try {
        table.values = markerValues;
        await context.sync();
        markerInfo = await findWordTableIndexByMarker(context, marker, warnings);
        if (markerInfo.table && typeof markerInfo.table.select === "function") {
          markerInfo.table.select();
          await context.sync();
        }
      } catch (error) {
        warnings.push(`insert marker: ${formatOfficeError(error)}`);
      }
    }

    if (marker || wordTableValuesHaveContent(values)) {
      try {
        const targetTable = markerInfo.table || table;
        targetTable.values = values;
        await context.sync();
      } catch (error) {
        warnings.push(`table.values: ${formatOfficeError(error)}`);
        throw error;
      }
    }
    const targetInfo = markerInfo.tableIndex !== null && markerInfo.tableIndex !== undefined
      ? markerInfo
      : await getWordTableTarget(context, { target: "Selection", selectionOnly: true }, warnings);
    return {
      host: "Word",
      inserted: true,
      table: true,
      rowCount,
      columnCount,
      insertLocation,
      tableIndex: targetInfo.tableIndex,
      detectedByMarker: Boolean(marker && markerInfo.tableIndex !== null && markerInfo.tableIndex !== undefined),
      selected: Boolean(input.selectInserted),
      applied: capability.applied,
      unsupported: capability.unsupported,
      attemptedButUnverified: capability.attemptedButUnverified,
      warnings,
    };
  });
}

function wordTableInsertLocations(requestedLocation) {
  const normalized = requestedLocation || Word.InsertLocation.end || "End";
  const candidates = [normalized];
  for (const fallback of [Word.InsertLocation.after || "After", Word.InsertLocation.end || "End"]) {
    if (fallback && !candidates.includes(fallback)) candidates.push(fallback);
  }
  return candidates;
}

async function wordInsertTable(input) {
  const rowCount = Math.max(1, Math.floor(input.rowCount || 1));
  const columnCount = Math.max(1, Math.floor(input.columnCount || 1));
  const values = normalizeWordTableValues(rowCount, columnCount, input.values);
  const requestedLocation = input.insertLocation || Word.InsertLocation.end || "End";
  const warnings = [];
  let lastError = null;
  for (const insertLocation of wordTableInsertLocations(requestedLocation)) {
    try {
      const result = await wordInsertTableAttempt(input, insertLocation, values, warnings);
      result.requestedInsertLocation = requestedLocation;
      result.insertLocationFallback = insertLocation !== requestedLocation;
      return result;
    } catch (error) {
      lastError = error;
      warnings.push(`insertTable ${insertLocation}: ${formatOfficeError(error)}`);
    }
  }
  const message = warnings.length ? warnings.join("; ") : formatOfficeError(lastError);
  const error = new Error(message);
  error.code = lastError?.code || "WORD_INSERT_TABLE_FAILED";
  error.details = { requestedLocation, rowCount, columnCount, warnings };
  throw error;
}

async function wordSelectTable(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const tableIndex = Math.max(0, Math.floor(Number(input.tableIndex)));
    const { table } = await getWordTableByIndex(context, tableIndex, warnings);
    if (!table) throw new Error(`Word table ${tableIndex} was not found.`);
    table.select();
    await context.sync();
    return { host: "Word", selected: true, tableIndex, warnings };
  });
}

async function wordReplaceTableValues(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    let tableIndex = input.tableIndex === undefined ? null : Math.max(0, Math.floor(Number(input.tableIndex)));
    let table;
    if (input.contentControlTag) {
      const resolved = await resolveWordTableSyncAnchor(context, input.contentControlTag, warnings);
      table = resolved.table;
    } else {
      const { tables } = await loadWordTables(context, warnings);
      table = tables[tableIndex];
      if (!table) throw new Error(`Word table ${tableIndex} was not found.`);
    }
    await loadWordTableForRead(context, table, tableIndex ?? 0, false, warnings);
    const beforeShape = readWordTableShape(table, warnings, `table ${tableIndex ?? "anchor"}`);
    const beforeRowCount = beforeShape.rowCount;
    const beforeColumnCount = beforeShape.columnCount;
    const values = normalizeWordTableValues(
      Array.isArray(input.values) ? input.values.length : 0,
      Math.max(0, ...((Array.isArray(input.values) ? input.values : []).map((row) => Array.isArray(row) ? row.length : 0))),
      input.values,
    );
    const rowCount = values.length;
    const columnCount = values[0]?.length || 0;
    if (!rowCount || !columnCount) throw new Error("word.replace_table_values requires a non-empty values matrix.");
    if (beforeColumnCount !== columnCount) {
      throw new Error(`Word table has ${beforeColumnCount} columns but source data has ${columnCount}. Column changes are not supported by table sync.`);
    }
    const headerRowCount = input.syncHeader === false ? Math.max(0, Math.min(beforeRowCount, Math.floor(Number(input.headerRowCount || 0)))) : 0;
    const existingValues = readTableValues(table, warnings, `table ${tableIndex ?? "anchor"}`);
    const targetValues = headerRowCount ? [...existingValues.slice(0, headerRowCount), ...values] : values;
    const targetRowCount = targetValues.length;
    const structuralChangesRequired = beforeRowCount !== targetRowCount;
    if (structuralChangesRequired && !input.allowStructuralChanges) {
      throw new Error(`Word table has ${beforeRowCount} rows but synchronization needs ${targetRowCount}. Set allowStructuralChanges=true after previewing the change.`);
    }

    if (targetRowCount > beforeRowCount) {
      table.addRows(Word.InsertLocation.end || "End", targetRowCount - beforeRowCount, targetValues.slice(beforeRowCount));
      await context.sync();
    } else if (targetRowCount < beforeRowCount) {
      const rows = getTableRows(table, warnings, `table ${tableIndex ?? "anchor"}`);
      await context.sync();
      const items = rows?.items || [];
      for (let rowIndex = items.length - 1; rowIndex >= targetRowCount; rowIndex -= 1) {
        items[rowIndex]?.delete();
      }
      await context.sync();
    }

    table.values = targetValues;
    table.load(["rowCount", "columnCount", "values"]);
    await context.sync();
    const verifiedValues = readTableValues(table, warnings, `table ${tableIndex ?? "anchor"}`);
    const verified = JSON.stringify(verifiedValues) === JSON.stringify(targetValues);
    return {
      host: "Word",
      updated: verified,
      tableIndex,
      contentControlTag: input.contentControlTag || "",
      rowCount: safeReadWordProperty(table, "rowCount", warnings, `table ${tableIndex ?? "anchor"}.rowCount`),
      columnCount: safeReadWordProperty(table, "columnCount", warnings, `table ${tableIndex ?? "anchor"}.columnCount`),
      beforeRowCount,
      beforeColumnCount,
      headerRowCount,
      structuralChangesApplied: structuralChangesRequired,
      warnings,
    };
  });
}

async function wordFormatTable(input = {}) {
  const target = input.target || "First";
  if (target === "Selection") {
    return Word.run(async (context) => {
      const warnings = [];
      const targetInfo = await getWordTableTarget(context, { target: "Selection" }, warnings);
      const table = targetInfo.table;
      if (table) applyWordTableStyleSnapshot(table, input || {}, warnings);
      if (input.selectTable && table && typeof table.select === "function") table.select();
      await context.sync();
      return {
        host: "Word",
        formatted: Boolean(table),
        table: Boolean(table),
        tableIndex: targetInfo.tableIndex ?? null,
        warnings,
        applied: Object.keys(input || {}).filter((key) => key !== "sessionId"),
      };
    });
  }
  const result = await wordFormatTables({ ...(input || {}), target: Object.prototype.hasOwnProperty.call(input, "tableIndex") ? "tableIndex" : "tableIndex", tableIndex: input.tableIndex || 0 });
  return {
    host: "Word",
    formatted: result.formatted,
    table: result.changedCount > 0,
    tableIndex: result.tables?.[0]?.tableIndex ?? null,
    warnings: result.warnings || [],
    applied: Object.keys(input || {}).filter((key) => key !== "sessionId"),
    batchResult: result,
  };
}

function parseWordTableMergedRegionsFromOoxml(ooxml = "") {
  const tableXml = extractWordTableOoxml(ooxml);
  if (!tableXml) return null;
  const rows = tableXml.match(/<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/g) || [];
  const regions = [];
  const warnings = [];
  let activeVertical = new Map();
  let rowCount = 0;
  let columnCount = 0;
  for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
    const cells = rows[rowIndex].match(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/g) || [];
    let columnIndex = 0;
    const nextActiveVertical = new Map();
    for (const cellXml of cells) {
      const tcPr = /<w:tcPr\b[^>]*>([\s\S]*?)<\/w:tcPr>/.exec(cellXml)?.[1] || "";
      const gridSpanMatch = /<w:gridSpan\b[^>]*?\/?>/.exec(tcPr);
      const gridSpanAttrs = gridSpanMatch ? parseXmlAttributes(gridSpanMatch[0]) : {};
      const span = Math.max(1, Number(gridSpanAttrs["w:val"] ?? gridSpanAttrs.val) || 1);
      const vMergeMatch = /<w:vMerge\b[^>]*?\/?>/.exec(tcPr);
      const vMergeAttrs = vMergeMatch ? parseXmlAttributes(vMergeMatch[0]) : {};
      const vValue = String(vMergeAttrs["w:val"] ?? vMergeAttrs.val ?? "").toLowerCase();
      const isRestart = Boolean(vMergeMatch) && vValue === "restart";
      const isContinue = Boolean(vMergeMatch) && !isRestart;
      if (isRestart) {
        const region = {
          startRow: rowIndex, startColumn: columnIndex,
          endRow: rowIndex, endColumn: columnIndex + span - 1,
          rowSpan: 1, columnSpan: span,
        };
        regions.push(region);
        activeVertical.set(columnIndex, region);
        nextActiveVertical.set(columnIndex, region);
      } else if (isContinue) {
        const region = activeVertical.get(columnIndex);
        if (region) {
          if (span !== region.columnSpan) warnings.push(`第 ${rowIndex + 1} 行第 ${columnIndex + 1} 列的纵向合并跨度（${span}）与起始行（${region.columnSpan}）不一致。`);
          region.endRow = rowIndex;
          region.rowSpan = region.endRow - region.startRow + 1;
          nextActiveVertical.set(columnIndex, region);
        } else {
          warnings.push(`第 ${rowIndex + 1} 行第 ${columnIndex + 1} 列存在没有 restart 起点的 vMerge 续行。`);
        }
      } else if (span > 1) {
        regions.push({
          startRow: rowIndex, startColumn: columnIndex,
          endRow: rowIndex, endColumn: columnIndex + span - 1,
          rowSpan: 1, columnSpan: span,
        });
      }
      columnIndex += span;
    }
    activeVertical = nextActiveVertical;
    rowCount = Math.max(rowCount, rowIndex + 1);
    columnCount = Math.max(columnCount, columnIndex);
  }
  regions.sort((a, b) => (a.startRow - b.startRow) || (a.startColumn - b.startColumn));
  return { regions, warnings, rowCount, columnCount };
}
async function getWordTableOoxmlState(context, table, tableIndex, warnings) {
  const label = `table ${tableIndex ?? ""}`.trim();
  try {
    if (typeof table?.load === "function") table.load(["rowCount", "columnCount", "values"]);
  } catch (error) {
    warnings.push(`${label}.load: ${formatOfficeError(error)}`);
  }
  requestWordTableOoxml(table, warnings, label);
  await context.sync();
  const ooxml = readCachedWordTableOoxml(table);
  const parsed = parseWordTableMergedRegionsFromOoxml(ooxml);
  const shape = typeof readWordTableShape === "function" ? readWordTableShape(table, warnings, label) : {};
  const rowCount = parsed?.rowCount || Number(shape?.rowCount || 0);
  const columnCount = parsed?.columnCount || Number(shape?.columnCount || 0);
  if (!parsed) warnings.push("Word 表格没有返回可解析的 WordOpenXML；无法权威确认合并区域。");
  return {
    ooxml, parsed, rowCount, columnCount,
    mergedCells: parsed ? parsed.regions.slice() : [],
    complete: Boolean(parsed),
    verified: Boolean(parsed),
    readMethod: "table.getRange().getOoxml()",
    warnings: parsed ? [...(parsed.warnings || [])] : [],
  };
}
function wordMergeIndex(value, field) {
  const number = Number(value);
  if (!Number.isInteger(number) || number < 0) {
    throw wordBatchError("INVALID_ARGUMENT", `${field} 必须是非负整数（Word 表格行列索引从 0 开始）。`, { field, value });
  }
  return number;
}
async function wordReadMergedCells(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const target = await getWordTableTarget(context, input, warnings);
    if (!target.table) {
      return {
        host: "Word", found: false, tableIndex: target.tableIndex ?? null, indexBase: 0,
        mergedCells: [], count: 0, mergedCount: 0, partial: false, partialCount: 0, partialMergedCells: [], complete: false, truncated: false,
        verified: false, readMethod: null, warnings,
      };
    }
    const state = await getWordTableOoxmlState(context, target.table, target.tableIndex, warnings);
    warnings.push(...(state.warnings || []));
    return {
      host: "Word", found: true, tableIndex: target.tableIndex ?? 0, indexBase: 0,
      mergedCells: state.mergedCells, count: state.mergedCells.length, mergedCount: state.mergedCells.length,
      partial: false, partialCount: 0, partialMergedCells: [],
      complete: state.complete, truncated: false, verified: state.verified, readMethod: state.readMethod,
      rowCount: state.rowCount, columnCount: state.columnCount, warnings,
    };
  });
}
async function wordReadTableCellsForMerge(context, table, rect, warnings, label) {
  const entries = [];
  for (let row = rect.startRow; row <= rect.endRow; row += 1) {
    for (let column = rect.startColumn; column <= rect.endColumn; column += 1) {
      const cell = getWordTableCell(table, row, column, warnings, `${label}[${row},${column}]`);
      const range = getWordTableCellRange(cell, warnings, `${label}[${row},${column}]`);
      if (range?.load) {
        try { range.load("text"); } catch (error) { warnings.push(`${label}[${row},${column}].load: ${formatOfficeError(error)}`); }
      }
      entries.push({ row, column, cell, range });
    }
  }
  await context.sync();
  return entries.map((entry) => ({
    row: entry.row, column: entry.column, cell: entry.cell,
    text: String(entry.range?.text ?? ""),
  }));
}
async function wordMergeTableCells(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const target = await getWordTableTarget(context, input, warnings);
    if (!target.table) throw wordBatchError("TABLE_NOT_FOUND", "No Word table found for merge.", { warnings });
    const startRow = wordMergeIndex(input.startRow, "startRow");
    const startColumn = wordMergeIndex(input.startColumn, "startColumn");
    const endRow = wordMergeIndex(input.endRow, "endRow");
    const endColumn = wordMergeIndex(input.endColumn, "endColumn");
    if (endRow < startRow || endColumn < startColumn) {
      throw wordBatchError("INVALID_ARGUMENT", "merge end cell must be after start cell.", { startRow, startColumn, endRow, endColumn });
    }
    const before = await getWordTableOoxmlState(context, target.table, target.tableIndex, warnings);
    warnings.push(...(before.warnings || []));
    if (before.rowCount > 0 && (endRow >= before.rowCount || endColumn >= before.columnCount)) {
      throw wordBatchError("INVALID_ARGUMENT", "merge cell index out of table bounds.", { tableIndex: target.tableIndex, rowCount: before.rowCount, columnCount: before.columnCount, startRow, startColumn, endRow, endColumn });
    }
    const rect = { startRow, startColumn, endRow, endColumn, rowSpan: endRow - startRow + 1, columnSpan: endColumn - startColumn + 1 };
    const beforeAreas = before.mergedCells;
    const overlapping = beforeAreas.filter((area) => (
      area.startRow <= rect.endRow && area.endRow >= rect.startRow
      && area.startColumn <= rect.endColumn && area.endColumn >= rect.startColumn
    ));
    const exact = overlapping.length === 1 && (
      overlapping[0].startRow === rect.startRow && overlapping[0].startColumn === rect.startColumn
      && overlapping[0].endRow === rect.endRow && overlapping[0].endColumn === rect.endColumn
    );
    if (overlapping.length && !exact) {
      throw wordBatchError("MERGE_OVERLAP", "请求区域与已有合并区域部分重叠，未尝试合并。", { tableIndex: target.tableIndex, target: rect, overlapping });
    }
    if (exact) {
      return {
        host: "Word", tableIndex: target.tableIndex ?? 0, indexBase: 0, ...rect,
        merged: true, changed: false, alreadyMerged: true, verified: before.verified,
        mergedCells: beforeAreas, count: beforeAreas.length, mergedCount: beforeAreas.length,
        complete: before.complete, truncated: false, readMethod: before.readMethod, warnings,
      };
    }
    if (before.complete && beforeAreas.some((area) => area.startRow <= endRow && area.endRow >= startRow && area.startColumn <= endColumn && area.endColumn >= startColumn)) {
      throw wordBatchError("MERGE_OVERLAP", "请求区域与已有合并区域重叠。", { tableIndex: target.tableIndex, target: rect });
    }
    const beforeTexts = await wordReadTableCellsForMerge(context, target.table, rect, warnings, "cell");
    const startCell = getWordTableCell(target.table, startRow, startColumn, warnings, "merge.start");
    const endCell = getWordTableCell(target.table, endRow, endColumn, warnings, "merge.end");
    if (!startCell || !endCell || typeof startCell.merge !== "function") {
      throw wordBatchError("HOST_UNSUPPORTED", "当前 Word 版本不支持 TableCell.merge，无法合并表格单元格。", { tableIndex: target.tableIndex, target: rect });
    }
    try {
      startCell.merge(endCell);
      await context.sync();
    } catch (error) {
      throw wordBatchError("MERGE_FAILED", `Word failed to merge table cells: ${formatOfficeError(error)}`, { tableIndex: target.tableIndex, target: rect });
    }
    const after = await getWordTableOoxmlState(context, target.table, target.tableIndex, warnings);
    warnings.push(...(after.warnings || []));
    const observed = after.mergedCells.find((area) => (
      area.startRow === rect.startRow && area.startColumn === rect.startColumn
      && area.endRow === rect.endRow && area.endColumn === rect.endColumn
    )) || null;
    let mergedText = "";
    const anchorCell = getWordTableCell(target.table, startRow, startColumn, warnings, "merge.after.anchor");
    const anchorRange = getWordTableCellRange(anchorCell, warnings, "merge.after.anchor");
    if (anchorRange?.load) {
      try { anchorRange.load("text"); } catch (error) { warnings.push(`merge.after.anchor.load: ${formatOfficeError(error)}`); }
    }
    await context.sync();
    mergedText = String(anchorRange?.text ?? "");
    const nonEmptyBefore = beforeTexts.filter((item) => item.text.trim() !== "");
    const missingTexts = nonEmptyBefore.filter((item) => !mergedText.includes(item.text));
    const contentPreserved = missingTexts.length === 0;
    if (!contentPreserved) warnings.push(`合并后回读的单元格文本缺少 ${missingTexts.length} 个原有非空单元格内容。`);
    if (!after.verified) warnings.push("WordOpenXML 不可用或不可解析，未能完成权威回读确认。");
    const verified = after.verified && Boolean(observed) && contentPreserved;
    if (!verified && after.verified) warnings.push("合并后的 WordOpenXML 回读未确认请求区域。");
    return {
      host: "Word", tableIndex: target.tableIndex ?? 0, indexBase: 0, ...rect,
      merged: Boolean(observed), changed: true, verified,
      mergedCells: after.mergedCells, count: after.mergedCells.length, mergedCount: after.mergedCells.length,
      complete: after.complete, truncated: false, readMethod: after.readMethod,
      beforeTexts, missingTexts, contentPreserved, mergedText, warnings,
    };
  });
}
async function wordUnmergeTableCells(input = {}) {
  return Word.run(async (context) => {
    const warnings = [];
    const target = await getWordTableTarget(context, input, warnings);
    if (!target.table) throw wordBatchError("TABLE_NOT_FOUND", "No Word table found for unmerge.", { warnings });
    const before = await getWordTableOoxmlState(context, target.table, target.tableIndex, warnings);
    warnings.push(...(before.warnings || []));
    const targets = [];
    if (Array.isArray(input.mergedCells) && input.mergedCells.length) {
      for (const entry of input.mergedCells) {
        const startRow = wordMergeIndex(entry.startRow, "startRow");
        const startColumn = wordMergeIndex(entry.startColumn, "startColumn");
        const endRow = wordMergeIndex(entry.endRow, "endRow");
        const endColumn = wordMergeIndex(entry.endColumn, "endColumn");
        if (endRow < startRow || endColumn < startColumn) throw wordBatchError("INVALID_ARGUMENT", "unmerge end cell must be after start cell.", { startRow, startColumn, endRow, endColumn });
        if (before.rowCount > 0 && (endRow >= before.rowCount || endColumn >= before.columnCount)) {
          throw wordBatchError("INVALID_ARGUMENT", "unmerge cell index out of table bounds.", { tableIndex: target.tableIndex, rowCount: before.rowCount, columnCount: before.columnCount, startRow, startColumn, endRow, endColumn });
        }
        targets.push({ startRow, startColumn, endRow, endColumn, rowSpan: endRow - startRow + 1, columnSpan: endColumn - startColumn + 1 });
      }
    } else if (input.all === true) {
      targets.push(...before.mergedCells);
    } else if (input.startRow !== undefined || input.endRow !== undefined || input.startColumn !== undefined || input.endColumn !== undefined) {
      const startRow = wordMergeIndex(input.startRow, "startRow");
      const startColumn = wordMergeIndex(input.startColumn, "startColumn");
      const endRow = wordMergeIndex(input.endRow, "endRow");
      const endColumn = wordMergeIndex(input.endColumn, "endColumn");
      if (endRow < startRow || endColumn < startColumn) throw wordBatchError("INVALID_ARGUMENT", "unmerge end cell must be after start cell.", { startRow, startColumn, endRow, endColumn });
      if (before.rowCount > 0 && (endRow >= before.rowCount || endColumn >= before.columnCount)) {
        throw wordBatchError("INVALID_ARGUMENT", "unmerge cell index out of table bounds.", { tableIndex: target.tableIndex, rowCount: before.rowCount, columnCount: before.columnCount, startRow, startColumn, endRow, endColumn });
      }
      const requested = { startRow, startColumn, endRow, endColumn };
      const overlapping = before.mergedCells.filter((area) => area.startRow <= endRow && area.endRow >= startRow && area.startColumn <= endColumn && area.endColumn >= startColumn);
      const partial = overlapping.filter((area) => !(
        area.startRow >= startRow && area.endRow <= endRow && area.startColumn >= startColumn && area.endColumn <= endColumn
      ));
      if (partial.length) throw wordBatchError("UNMERGE_PARTIAL_REGION", "请求区域切穿了已有合并区域，请指定完整合并区域。", { tableIndex: target.tableIndex, requested, partial });
      targets.push(...overlapping);
    } else {
      throw wordBatchError("INVALID_ARGUMENT", "word.unmerge_table_cells 需要 mergedCells、start/end 矩形或 all=true。", { tableIndex: target.tableIndex });
    }
    const results = [];
    let pendingSync = false;
    for (const rect of targets) {
      const overlapping = before.mergedCells.filter((area) => (
        area.startRow <= rect.endRow && area.endRow >= rect.startRow
        && area.startColumn <= rect.endColumn && area.endColumn >= rect.startColumn
      ));
      const partial = overlapping.filter((area) => !(
        area.startRow >= rect.startRow && area.endRow <= rect.endRow
        && area.startColumn >= rect.startColumn && area.endColumn <= rect.endColumn
      ));
      if (partial.length) {
        results.push({ ...rect, ok: false, verified: false, error: "UNMERGE_PARTIAL_REGION", message: "请求区域切穿了已有合并区域，请指定完整合并区域。", partial });
        continue;
      }
      const existing = overlapping.find((area) => (
        area.startRow === rect.startRow && area.startColumn === rect.startColumn && area.endRow === rect.endRow && area.endColumn === rect.endColumn
      ));
      if (!existing) {
        results.push({ ...rect, ok: true, alreadyUnmerged: true, changed: false });
        continue;
      }
      const cell = getWordTableCell(target.table, rect.startRow, rect.startColumn, warnings, "unmerge.anchor");
      if (!cell || typeof cell.split !== "function") {
        results.push({ ...rect, ok: false, verified: false, error: "HOST_UNSUPPORTED", message: "当前 Word 版本不支持 TableCell.split。" });
        continue;
      }
      try {
        cell.split(rect.rowSpan || (rect.endRow - rect.startRow + 1), rect.columnSpan || (rect.endColumn - rect.startColumn + 1));
        pendingSync = true;
        results.push({ ...rect, ok: true, changed: true });
      } catch (error) {
        results.push({ ...rect, ok: false, verified: false, error: "UNMERGE_FAILED", message: formatOfficeError(error) });
      }
    }
    if (pendingSync) {
      try { await context.sync(); } catch (error) {
        warnings.push(`unmerge sync: ${formatOfficeError(error)}`);
      }
    }
    const after = await getWordTableOoxmlState(context, target.table, target.tableIndex, warnings);
    warnings.push(...(after.warnings || []));
    for (const result of results) {
      if (!result.ok) { result.verified = false; continue; }
      if (result.alreadyUnmerged) { result.verified = before.verified && !after.mergedCells.some((area) => (
        area.startRow === result.startRow && area.startColumn === result.startColumn && area.endRow === result.endRow && area.endColumn === result.endColumn
      )); continue; }
      const remaining = after.mergedCells.some((area) => area.startRow <= result.endRow && area.endRow >= result.startRow && area.startColumn <= result.endColumn && area.endColumn >= result.startColumn);
      result.remainingOverlap = remaining;
      result.verified = after.verified && !remaining;
    }
    const unmergedCells = results.filter((item) => item.ok && !item.alreadyUnmerged);
    const verified = after.verified && results.every((item) => item.verified === true);
    if (!after.verified) warnings.push("WordOpenXML 不可用或不可解析，未能完成取消合并的权威回读确认。");
    if (!verified) warnings.push("取消合并后的原生回读未能确认所有目标区域均已拆开。");
    return {
      host: "Word", tableIndex: target.tableIndex ?? 0, indexBase: 0,
      unmerged: unmergedCells.length > 0, changed: unmergedCells.length > 0, verified,
      unmergedCount: unmergedCells.length, unmergedCells,
      remainingMergedCells: after.mergedCells, remainingMergedCount: after.mergedCells.length,
      complete: after.complete, truncated: false, readMethod: after.readMethod,
      results, warnings,
    };
  });
}

async function wordSetParagraph(input) {
  try {
    return await Word.run(async (context) => {
      const range = context.document.getSelection();
      range.load("text");
      const paragraphResult = await applyWordParagraphFormatting(context, range, input || {});
      await context.sync();
      return {
        host: "Word",
        paragraphFormatted: true,
        paragraphsFormatted: paragraphResult.paragraphCount,
        paragraphResults: paragraphResult.paragraphs,
        warnings: paragraphResult.warnings,
        length: range.text.length,
        applied: Object.keys(input || {}).filter((key) => key !== "sessionId"),
      };
    });
  } catch (error) {
    throw new Error(`word.set_paragraph failed while applying paragraph formatting to the current selection: ${formatOfficeError(error)}`);
  }
}

function waitForCommandLoop(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}


// ── 极简面板：状态展示与 DSH 对接 ────────────────────────────────────────
// 面板没有日志区，log 只保留调用点，排查时看浏览器控制台。
function log(message, payload) {
  if (globalThis.console?.debug) globalThis.console.debug("[connector-suite-dsh]", message, payload ?? "");
}

function setStatus(value) {
  if (statusNode) statusNode.textContent = value;
}

async function enableStartupAndHide() {
  // 共享运行时让加载项在后台保持存活，DSH 才能随时下发命令。
  try {
    if (Office.addin?.setStartupBehavior) await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
  } catch (error) {
    log("startup behavior unavailable", { message: error.message });
  }
}

async function registerSession() {
  // 身份读不出来就按失败处理，不注册半截身份：会话没有可验证文档键的话面板会标"文档身份无效"。
  const documentIdentity = await readDocumentIdentity();
  const documentName = documentIdentity.name || "未命名文档";
  const documentKey = officeDocumentKey(documentIdentity);
  if (!documentKey) throw new Error("无法识别当前文档身份");
  const normalizedHost = host === "Excel" ? "excel" : host === "Word" ? "word" : String(host || "").toLowerCase();
  // 会话号由文档键决定：同一个文档重开、重新注册都回到同一个会话，绑定的对话不会丢。
  const nextSessionId = `office-${normalizedHost}-${officeHash(documentKey)}`;
  const json = await request("/api/sessions/register", {
    method: "POST",
    body: JSON.stringify({
      sessionId: nextSessionId,
      token: token || undefined,
      host,
      documentName,
      documentKey,
      documentIdentity,
      capabilities: capabilitiesForHost(),
      commandProtocol: "execution-id-v1",
      clientVersion: OFFICE_CONNECTOR_CLIENT_VERSION,
      clientBuild: OFFICE_CONNECTOR_CLIENT_BUILD,
    }),
  });
  token = json.token;
  sessionId = json.session.sessionId;
  localStorage.setItem("officeConnectorSessionToken", token);
  localStorage.removeItem("officeConnectorSessionId");
  if (sessionNode) sessionNode.textContent = sessionId;
  if (documentNode) documentNode.textContent = documentName;
  setStatus("已连接 DSH，等待指令");
}

async function heartbeat() {
  if (!token || !sessionId) return;
  const documentIdentity = await readDocumentIdentity().catch(() => null);
  await request(`/api/sessions/${sessionId}/heartbeat`, {
    method: "POST",
    body: JSON.stringify({ documentIdentity, commandProtocol: "execution-id-v1" }),
  }).catch(async (error) => {
    if (isRecoverableSessionError(error)) {
      setStatus("连接已刷新，正在重新注册会话");
      token = "";
      localStorage.removeItem("officeConnectorSessionToken");
      await registerSession();
      return;
    }
    setStatus(`心跳失败：${error.message}`);
  });
}

async function executeCommand(command) {
  const officeCommandResult = await executeOfficeCommand(command);
  if (officeCommandResult) return officeCommandResult;
  if (command.toolName === "excel.read_selection") return excelReadSelection(command.input);
  if (command.toolName === "excel.select_range") return excelSelectRange(command.input);
  if (command.toolName === "excel.list_worksheets") return excelListWorksheets(command.input);
  if (command.toolName === "excel.add_worksheet") return excelAddWorksheet(command.input);
  if (command.toolName === "excel.rename_worksheet") return excelRenameWorksheet(command.input);
  if (command.toolName === "excel.delete_worksheet") return excelDeleteWorksheet(command.input);
  if (command.toolName === "excel.read_range") return excelReadRange(command.input);
  if (command.toolName === "excel.ensure_named_range_anchor") return excelEnsureNamedRangeAnchor(command.input);
  if (command.toolName === "excel.read_named_range") return excelReadNamedRange(command.input);
  if (command.toolName === "excel.write_range") return excelWriteRange(command.input);
  if (command.toolName === "excel.format_range") return excelFormatRange(command.input);
  if (command.toolName === "excel.merge_cells") return excelMergeCells(command.input);
  if (command.toolName === "excel.unmerge_cells") return excelUnmergeCells(command.input);
  if (command.toolName === "excel.read_merged_cells") return excelReadMergedCells(command.input);
  if (command.toolName === "excel.get_column_widths") return excelGetColumnWidths(command.input);
  if (command.toolName === "excel.autofit_columns") return excelAutofitColumns(command.input);
  if (command.toolName === "excel.apply_report_table_preset") return excelApplyReportTablePreset(command.input);
  if (command.toolName === "excel.list_tables") return excelListTables(command.input);
  if (command.toolName === "excel.add_table") return excelAddTable(command.input);
  if (command.toolName === "excel.format_table") return excelFormatTable(command.input);
  if (command.toolName === "excel.delete_table") return excelDeleteTable(command.input);
  if (command.toolName === "excel.add_comment") return excelAddComment(command.input);
  if (command.toolName === "excel.add_image") return excelAddImage(command.input);
  if (command.toolName === "excel.format_image") return excelFormatImage(command.input);
  if (command.toolName === "excel.delete_image") return excelDeleteImage(command.input);
  if (command.toolName === "excel.clear_range") return excelClearRange(command.input);
  if (command.toolName === "excel.insert_range") return excelInsertRange(command.input);
  if (command.toolName === "excel.delete_range") return excelDeleteRange(command.input);
  if (command.toolName === "excel.set_data_validation") return excelSetDataValidation(command.input);
  if (command.toolName === "excel.get_data_validation") return excelGetDataValidation(command.input);
  if (command.toolName === "excel.list_comments") return excelListComments(command.input);
  if (command.toolName === "excel.read_used_range") return excelReadUsedRange(command.input);
  if (command.toolName === "excel.find_cells") return excelFindCells(command.input);
  if (command.toolName === "excel.write_blocks") return excelWriteBlocks(command.input);
  if (command.toolName === "word.read_selection") return wordReadSelection(command.input);
  if (command.toolName === "word.read_document_identity") return wordReadDocumentIdentity(command.input);
  if (command.toolName === "word.insert_text") return wordInsertText(command.input);
  if (command.toolName === "word.add_comment") return wordAddComment(command.input);
  if (command.toolName === "word.add_comment_to_range") return wordAddCommentToRange(command.input);
  if (command.toolName === "word.find_text") return wordFindText(command.input);
  if (command.toolName === "word.replace_text_tracked") return wordReplaceTextTracked(command.input);
  if (command.toolName === "word.replace_text_batch") return wordReplaceTextBatch(command.input);
  if (command.toolName === "word.read_comments") return wordReadComments(command.input);
  if (command.toolName === "word.read_revisions") return wordReadRevisions(command.input);
  if (command.toolName === "word.read_tables") return wordReadTables(command.input);
  if (command.toolName === "word.apply_table_settings") return wordApplyTableSettings(command.input);
  if (command.toolName === "word.select_table") return wordSelectTable(command.input);
  if (command.toolName === "word.read_table_style") return wordReadTableStyle(command.input);
  if (command.toolName === "word.format_tables") return wordFormatTables(command.input);
  if (command.toolName === "word.copy_table_style") return wordCopyTableStyle(command.input);
  if (command.toolName === "word.read_document_structure") return wordReadDocumentStructure(command.input);
  if (command.toolName === "word.insert_table") return wordInsertTable(command.input);
  if (command.toolName === "word.replace_table_values") return wordReplaceTableValues(command.input);
  if (command.toolName === "word.ensure_table_sync_anchor") return wordEnsureTableSyncAnchor(command.input);
  if (command.toolName === "word.resolve_table_sync_anchor") return wordResolveTableSyncAnchor(command.input);
  if (command.toolName === "word.insert_image") return wordInsertImage(command.input);
  if (command.toolName === "word.format_image") return wordFormatImage(command.input);
  if (command.toolName === "word.delete_image") return wordDeleteImage(command.input);
  if (command.toolName === "word.format_table") return wordFormatTable(command.input);
  if (command.toolName === "word.merge_table_cells") return wordMergeTableCells(command.input);
  if (command.toolName === "word.unmerge_table_cells") return wordUnmergeTableCells(command.input);
  if (command.toolName === "word.read_merged_cells") return wordReadMergedCells(command.input);
  if (command.toolName === "word.set_paragraph") return wordSetParagraph(command.input);
  if (command.toolName === "word.format_paragraphs") return wordFormatParagraphs(command.input);
  if (command.toolName === "word.apply_document_preset") return wordApplyDocumentPreset(command.input);
  if (command.toolName === "word.format_news_article") return wordFormatNewsArticle(command.input);
  if (command.toolName === "word.apply_style") return wordApplyStyle(command.input);
  if (command.toolName === "word.format_selection") return wordFormatSelection(command.input);
  throw new Error(`Unsupported command: ${command.toolName}`);
}

async function pollOnce(waitMs = 0) {
  if (!token || !sessionId) return { handled: false, waited: false, busy: false };
  const blocked = globalThis.officeConnectorReceiptBlocks || (globalThis.officeConnectorReceiptBlocks = Object.create(null));
  const firstBlock = Object.values(blocked)[0];
  if (firstBlock) {
    setStatus(`命令回执被拒绝（${firstBlock.code || firstBlock.httpStatus}），会话已阻断，请核实并对账`);
    return { handled: false, waited: false, busy: true, blocked: true };
  }
  const query = waitMs > 0 ? `?waitMs=${Math.min(Math.max(Math.floor(waitMs), 0), 25000)}` : "";
  const json = await request(`/api/sessions/${sessionId}/commands/next${query}`, { method: "GET" });
  // 服务端真的挂起等过（waited）就不用再补睡；忙或旧版立即返回才补一个短等待。
  if (!json.command) return { handled: false, waited: json.waited === true, busy: json.busy === true };
  const identity = { sessionId, executionId: json.command.executionId, documentKey: json.command.target?.documentKey || json.command.input?.__wpsConnectorTarget?.documentKey, toolName: json.command.toolName };
  let heartbeatBusy = false;
  const heartbeatTimer = setInterval(() => {
    if (heartbeatBusy || !identity.executionId) return;
    heartbeatBusy = true;
    void request(`/api/commands/${json.command.commandId}/heartbeat`, { method: "POST", body: JSON.stringify({ ...identity, activeCommandId: json.command.commandId }) })
      .catch(() => {}).finally(() => { heartbeatBusy = false; });
  }, 5000);
  let receipt;
  try {
    const target = json.command.input?.__wpsConnectorTarget;
    const currentKey = officeDocumentKey(await readDocumentIdentity());
    if (!target?.documentKey || !currentKey || target.sessionId !== sessionId || target.documentKey !== currentKey || String(target.host || '').toLowerCase() !== String(host || '').toLowerCase()) {
      const mismatch = new Error("无法确认命令目标与当前 Office 文档一致，已拒绝执行。");
      mismatch.code = "COMMAND_TARGET_MISMATCH";
      throw mismatch;
    }
    const result = await executeCommand(json.command);
    receipt = { ...identity, ok: true, result };
  } catch (error) {
    receipt = {
        ...identity,
        ok: false,
        error: {
          code: error.code || "ADDIN_ERROR",
          message: error.message,
          details: error.details || null,
        },
      };
    log("command failed", { message: error.message });
  } finally {
    clearInterval(heartbeatTimer);
  }
  const receiptBody = JSON.stringify(receipt);
  for (;;) {
    try {
      await request(`/api/commands/${json.command.commandId}/result`, { method: "POST", body: receiptBody });
      break;
    } catch (error) {
      const status = Number(error?.httpStatus || 0);
      const code = String(error?.code || "");
      const permanent = /^(COMMAND_|RECEIPT_|UNAUTHORIZED|FORBIDDEN|INVALID_SESSION_TOKEN|SESSION_NOT_FOUND)/.test(code)
        || (status >= 400 && status < 500 && ![408, 425, 429].includes(status));
      if (permanent) {
        blocked[sessionId] = { commandId: json.command.commandId, receiptBody, code, httpStatus: status };
        setStatus(`命令回执被拒绝（${code || status}），会话已阻断，请核实并对账`);
        log("command receipt blocked", { sessionId, commandId: json.command.commandId, code, httpStatus: status });
        return { handled: false, waited: false, busy: true, blocked: true };
      }
      await new Promise((resolve) => setTimeout(resolve, 2000));
    }
  }
  return { handled: true, waited: false, busy: false };
}

async function startCommandLoop() {
  if (commandLoopStarted) return;
  commandLoopStarted = true;
  let retryDelayMs = 250;
  while (commandLoopStarted) {
    if (!token) {
      await waitForCommandLoop(250);
      continue;
    }
    try {
      const outcome = await pollOnce(20000);
      retryDelayMs = 250;
      if (outcome.blocked) { await waitForCommandLoop(5000); continue; }
      // 旧版 Bridge 忽略 waitMs 立即返回 command:null，或会话正忙时，补一个短等待避免空转。
      if (!outcome.handled && !outcome.waited) await waitForCommandLoop(250);
    } catch (error) {
      log("command loop failed", { code: error.code || "", message: error.message });
      if (isRecoverableSessionError(error)) {
        token = "";
        localStorage.removeItem("officeConnectorSessionToken");
        try {
          await registerSession();
          retryDelayMs = 250;
          continue;
        } catch (registerError) {
          log("command loop re-register failed", { message: registerError.message });
        }
      } else {
        setStatus(`命令通道重连中：${error.message}`);
      }
      await waitForCommandLoop(retryDelayMs);
      retryDelayMs = Math.min(retryDelayMs * 2, 5000);
    }
  }
}

refreshButton?.addEventListener("click", () => {
  setStatus("正在刷新连接状态…");
  registerSession().catch((error) => setStatus(`连接 DSH 失败：${error.message}`));
});

Office.onReady(async (info) => {
  host = info.host === Office.HostType.Excel ? "Excel" : info.host === Office.HostType.Word ? "Word" : String(info.host);
  if (hostNode) hostNode.textContent = host;
  setStatus("Office 已初始化，正在连接 DSH");
  try {
    await enableStartupAndHide();
    await registerSession();
    void startCommandLoop();
    setInterval(() => { void heartbeat(); }, 5000);
  } catch (error) {
    setStatus(`连接 DSH 失败：${error.message}`);
    log("register failed", { message: error.message });
  }
});
