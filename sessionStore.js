// 会话与命令队列。
// 这是 DSH 与文档加载项之间的中间层：
//   DSH 调用工具 → 命令入队 → 加载项轮询取走 → 加载项在文档里执行 → 回传结果 → DSH 拿到结果
// 字段名与旧 bridge 保持一致，这样加载项不需要改代码就能继续工作。
import { createHash, randomUUID } from 'node:crypto';

// ── 可调参数（都可用环境变量覆盖，与旧 bridge 同名）──────────────────────
const num = (value, fallback) => {
  const n = Number(value);
  return Number.isFinite(n) && n > 0 ? n : fallback;
};

export const config = {
  commandTimeoutMs: num(process.env.WPS_CONNECTOR_COMMAND_TIMEOUT_MS, 60000),
  sessionOfflineMs: num(process.env.WPS_CONNECTOR_SESSION_OFFLINE_MS, 30000),
  sessionRetainOfflineMs: num(process.env.WPS_CONNECTOR_SESSION_RETAIN_OFFLINE_MS, 300000),
  maxOfflineSessions: num(process.env.WPS_CONNECTOR_MAX_OFFLINE_SESSIONS, 200),
  commandPumpGraceMs: num(process.env.WPS_CONNECTOR_COMMAND_PUMP_GRACE_MS, 5000),
  commandPumpStaleMs: num(process.env.WPS_CONNECTOR_COMMAND_PUMP_STALE_MS, 30000),
  sessionInFlightGraceMs: num(process.env.WPS_CONNECTOR_SESSION_IN_FLIGHT_GRACE_MS, 120000),
  // Completed/failed command results are retained for late idempotent lookups, then pruned.
  commandResultTtlMs: num(process.env.WPS_CONNECTOR_COMMAND_RESULT_TTL_MS, 600000),
  maxRetainedCommands: num(process.env.WPS_CONNECTOR_MAX_RETAINED_COMMANDS, 500),
  // 字节上限：结果按 TTL、数量、字节三重限制淘汰，三者任一超限就从最旧的终态命令开始删。
  maxRetainedCommandBytes: num(process.env.WPS_CONNECTOR_MAX_RETAINED_COMMAND_BYTES, 8 * 1024 * 1024),
  // 去重记录单独保留，只存键、摘要、命令号和时间，不存结果本体。
  maxDedupeRecords: num(process.env.WPS_CONNECTOR_MAX_DEDUPE_RECORDS, 2000),
  maxDedupeRecordBytes: num(process.env.WPS_CONNECTOR_MAX_DEDUPE_RECORD_BYTES, 512 * 1024),
  dedupeRecordTtlMs: num(process.env.WPS_CONNECTOR_DEDUPE_RECORD_TTL_MS, 600000),
};

// ── 命令状态机 ──────────────────────────────────────────────────────────
//   queued → dispatched → completed / failed
//   未领用超时：queued → cancelled（绝不再派发）
//   已派发超时：dispatched → unknown（写锁一直占着，直到显式对账）
//   迟到回执：只进 lateReceipts 独立账本，不改写已经返回给调用方的结论
export const COMMAND_STATUS = Object.freeze({
  QUEUED: 'queued',
  DISPATCHED: 'dispatched',
  COMPLETED: 'completed',
  FAILED: 'failed',
  CANCELLED: 'cancelled',
  UNKNOWN: 'unknown',
});

const ACTIVE_STATUSES = new Set([COMMAND_STATUS.QUEUED, COMMAND_STATUS.DISPATCHED]);

export const commandIsActive = (command) => ACTIVE_STATUSES.has(command?.status);

/** 已派发但结论未定的命令：写锁必须一直占着，unknown 直到对账才放锁。 */
export const commandHoldsWriteLock = (command) => command?.status === COMMAND_STATUS.DISPATCHED
  || (command?.status === COMMAND_STATUS.UNKNOWN && !command.reconciled);

// ── 状态（放在工厂里，方便测试时隔离）───────────────────────────────────
function createPollMetrics() {
  return {
    nextRequests: 0,
    immediateCommand: 0,
    busy: 0,
    waited: 0,
    timedOut: 0,
    aborted: 0,
    requeued: 0,
    wakeCount: 0,
    wakeLatencyMsSum: 0,
    wakeLatencyMsMax: 0,
  };
}

export function createStore() {
  return {
    sessions: new Map(),
    commands: new Map(),
    waiters: new Map(),
    dedupe: new Map(),
    pollMetrics: createPollMetrics(),
  };
}

/** 轮询计数只用于测量，不参与任何派发判断；失败绝不能影响主流程。 */
export function recordPollMetric(store, name, value = 1) {
  try {
    if (!(store.pollMetrics && typeof store.pollMetrics === 'object')) store.pollMetrics = createPollMetrics();
    const metrics = store.pollMetrics;
    if (name === 'wakeLatencyMs') {
      const ms = Math.max(0, Number(value) || 0);
      metrics.wakeCount += 1;
      metrics.wakeLatencyMsSum += ms;
      if (ms > metrics.wakeLatencyMsMax) metrics.wakeLatencyMsMax = ms;
      return;
    }
    if (Object.prototype.hasOwnProperty.call(metrics, name)) metrics[name] += Number(value) || 0;
  } catch { /* 测量失败不影响派发 */ }
}

export function pollMetricsSnapshot(store) {
  const metrics = (store && store.pollMetrics) || createPollMetrics();
  const wakeCount = Number(metrics.wakeCount) || 0;
  return {
    ...metrics,
    wakeLatencyMsAvg: wakeCount ? Math.round((Number(metrics.wakeLatencyMsSum) || 0) / wakeCount) : 0,
  };
}

function dedupeMap(store) {
  if (!(store.dedupe instanceof Map)) store.dedupe = new Map();
  return store.dedupe;
}

function commandTerminalAtMs(command) {
  const value = Date.parse(command.completedAt || command.cancelledAt || command.timedOutAt || command.createdAt || 0);
  return Number.isFinite(value) ? value : 0;
}

/** 结果本体的字节数；算过一次就缓存，避免每次淘汰都重新序列化。 */
function commandRetainedBytes(command) {
  if (Number.isFinite(command.retainedBytes)) return command.retainedBytes;
  let bytes = 0;
  try {
    bytes = Buffer.byteLength(JSON.stringify(command.result ?? command.error ?? null) ?? '', 'utf8');
  } catch { bytes = 0; }
  command.retainedBytes = bytes;
  return bytes;
}

/** 排队中没人领的命令到点必须作废，否则它会在超时之后被悄悄派发出去。 */
function sweepUndispatchedCommands(store, now) {
  for (const command of store.commands.values()) {
    if (command.status !== COMMAND_STATUS.QUEUED) continue;
    const createdAt = Date.parse(command.createdAt || 0);
    if (!Number.isFinite(createdAt) || now - createdAt <= config.commandTimeoutMs) continue;
    expireCommand(command, config.commandTimeoutMs);
  }
}

/** 丢弃已终态、且不再占用写锁的命令：TTL、数量、字节三重限制。 */
export function pruneCommands(store) {
  const now = Date.now();
  sweepUndispatchedCommands(store, now);
  const referenced = new Set();
  for (const session of store.sessions.values()) {
    if (session.inFlightCommandId) referenced.add(session.inFlightCommandId);
  }
  // 在途命令、占写锁的命令、已超时但还没对账的命令一律不淘汰。
  // 从最新往回留：超限时丢掉的必须是最旧的结果，最新的结果优先保留给调用方重试。
  const terminal = [...store.commands.values()]
    .filter((command) => !commandIsActive(command) && !commandHoldsWriteLock(command) && !referenced.has(command.commandId))
    .sort((a, b) => commandTerminalAtMs(b) - commandTerminalAtMs(a));
  let kept = 0;
  let keptBytes = 0;
  const doomed = [];
  for (const command of terminal) {
    const at = commandTerminalAtMs(command);
    const expired = Number.isFinite(at) && now - at > config.commandResultTtlMs;
    const bytes = commandRetainedBytes(command);
    const overCount = kept >= config.maxRetainedCommands;
    const overBytes = keptBytes + bytes > config.maxRetainedCommandBytes;
    if (expired || overCount || overBytes) {
      doomed.push(command);
      continue;
    }
    kept += 1;
    keptBytes += bytes;
  }
  for (const command of doomed) store.commands.delete(command.commandId);
  pruneDedupeRecords(store, now);
}

/** 去重记录按 TTL、数量、字节淘汰；在途或未对账的命令对应的记录不淘汰。 */
function pruneDedupeRecords(store, now = Date.now()) {
  const map = dedupeMap(store);
  const records = [...map.values()].sort((a, b) => Date.parse(b.createdAt || 0) - Date.parse(a.createdAt || 0));
  let kept = 0;
  let keptBytes = 0;
  const doomed = [];
  for (const record of records) {
    const bytes = Number(record.bytes) || 0;
    const command = store.commands.get(record.commandId);
    const live = Boolean(command) && (commandIsActive(command) || commandHoldsWriteLock(command));
    if (live) { kept += 1; keptBytes += bytes; continue; }
    // 命令本体已按保留策略淘汰：留墓碑而不是删记录。
    // 删掉的话同一个请求号会被当成全新请求重放一次写操作，而调用方根本不知道
    // 上一次到底写没写成功——宁可让重试明确失败，也不要静默写第二遍。
    if (!command && !record.evicted) { record.evicted = true; record.evictedAt = nowIso(); }
    const at = Date.parse(record.createdAt || 0);
    const expired = Number.isFinite(at) && now - at > config.dedupeRecordTtlMs;
    const overCount = kept >= config.maxDedupeRecords;
    const overBytes = keptBytes + bytes > config.maxDedupeRecordBytes;
    if (expired || overCount || overBytes) { doomed.push(record); continue; }
    kept += 1;
    keptBytes += bytes;
  }
  for (const record of doomed) map.delete(record.key);
}

// ── 小工具 ──────────────────────────────────────────────────────────────
export const nowIso = () => new Date().toISOString();
export const normalizeText = (value) => String(value ?? '').trim();

export function queryBool(value, fallback = false) {
  if (value === undefined || value === null || value === '') return fallback;
  return /^(1|true|yes|on)$/i.test(String(value));
}

/**
 * 把加载项上报的宿主名归一成 et / wpp / excel / word / wps。
 * Office 和 WPS 必须分开：两者用的是两套加载项、两套工具名（et 与 wpp 对 excel 与 word），
 * 混成同一个值的话面板会把 Excel 文档标成"WPS 表格"，工具也会被派到错的宿主上。
 * 先判 Office：'excel' 不含 'et'，'word' 不含 'wpp'，顺序换不换都不误伤，但先判更直白。
 */
export function normalizeHost(value) {
  const text = String(value ?? '').toLowerCase();
  if (text.includes('excel')) return 'excel';
  if (text.includes('word')) return 'word';
  if (text.includes('spreadsheet') || text.includes('et')) return 'et';
  if (text.includes('writer') || text.includes('wpp')) return 'wpp';
  return value || 'wps';
}

/** 去掉 documentKey 上的 "et::" / "wpp::" 前缀。 */
export function canonicalDocumentKey(value) {
  const text = normalizeText(value);
  return /^(et|wpp)::/.test(text) ? text.replace(/^(et|wpp)::/, '') : text;
}

/** 会话没有 documentKey 时，依次用路径、网址、文档名、会话号顶上。 */
export function documentKeyFor(session) {
  return session.documentKey
    || session.documentIdentity?.fullPath
    || session.documentIdentity?.url
    || session.documentName
    || session.sessionId;
}

export function sessionLastSeenMs(session) {
  const value = Date.parse(session?.lastSeenAt || session?.registeredAt || 0);
  return Number.isFinite(value) ? value : 0;
}

/** 工具名决定它只能在哪种宿主里执行。 */
export function expectedHostForTool(toolName) {
  if (toolName.startsWith('et.')) return 'et';
  if (toolName.startsWith('wpp.')) return 'wpp';
  if (toolName.startsWith('excel.')) return 'excel';
  if (toolName.startsWith('word.')) return 'word';
  return '';
}

// ── 幂等键与规范化请求摘要 ──────────────────────────────────────────────
/** 参与幂等键的请求号字段：既用来算键，也必须从下发给宿主的参数里删掉。 */
const IDEMPOTENCY_INPUT_KEYS = ['requestId', 'idempotencyKey'];

function protocolError(code, message, details = {}, status = 409) {
  return { code, status, message, details };
}

/**
 * 稳定序列化：键排序、丢弃 undefined/函数/符号、环检测。
 * 同样的请求无论 JSON 键顺序如何，都必须算出同一个摘要，否则重试会被误判成"不同载荷"。
 */
function stableStringify(value, seen = new Set()) {
  if (value === null) return 'null';
  const type = typeof value;
  if (type === 'number') return Number.isFinite(value) ? JSON.stringify(value) : 'null';
  if (type === 'boolean' || type === 'string') return JSON.stringify(value);
  if (type === 'undefined' || type === 'function' || type === 'symbol') return undefined;
  if (type === 'bigint') return JSON.stringify(String(value));
  if (type !== 'object') return JSON.stringify(String(value));
  if (seen.has(value)) throw protocolError('INVALID_ARGUMENT', '请求参数不能包含循环引用。', {}, 400);
  seen.add(value);
  try {
    if (typeof value.toJSON === 'function') {
      const json = value.toJSON();
      if (json !== value) {
        const text = stableStringify(json, seen);
        if (text !== undefined) return text;
      }
    }
    if (Array.isArray(value)) {
      const parts = value.map((item) => {
        const text = stableStringify(item, seen);
        return text === undefined ? 'null' : text;
      });
      return `[${parts.join(',')}]`;
    }
    const parts = [];
    for (const key of Object.keys(value).sort()) {
      const text = stableStringify(value[key], seen);
      if (text === undefined) continue;
      parts.push(`${JSON.stringify(key)}:${text}`);
    }
    return `{${parts.join(',')}}`;
  } finally {
    seen.delete(value);
  }
}

/** 规范化请求摘要：只对调用方给的参数算，不含会话注入的作用域和目标身份。 */
export function canonicalRequestDigest(value) {
  const text = stableStringify(value);
  return createHash('sha256').update(text === undefined ? 'undefined' : text, 'utf8').digest('hex');
}

/**
 * 幂等键必须同时绑定：授权域、会话、文档、工具、稳定请求 ID、规范化请求摘要。
 * 少任何一项都会把"另一个授权域的同名请求"或"同会话另一个文档的同名请求"误当成同一次调用。
 */
export function buildIdempotencyKey({ authScope, sessionId, documentKey, toolName, requestId, digest }) {
  const fields = { authScope, sessionId, documentKey, toolName, requestId, digest };
  const missing = Object.entries(fields).filter(([, value]) => typeof value !== 'string' || !value).map(([name]) => name);
  if (missing.length) {
    throw protocolError('INVALID_ARGUMENT', `幂等键缺少必要组成部分：${missing.join(', ')}。`, { missing }, 400);
  }
  return createHash('sha256').update(Object.values(fields).join('\u0000'), 'utf8').digest('hex');
}

/**
 * 去重表的查找键：只绑"这是哪一次调用"，不绑载荷。
 * 载荷摘要单独存在记录里——只有这样才能识别"同一个请求号、另一份参数"并明确拒绝，
 * 而不是换一个键把它当成一次全新调用放过去。
 */
export function buildIdempotencyScopeKey({ authScope, sessionId, documentKey, toolName, requestId }) {
  const fields = { authScope, sessionId, documentKey, toolName, requestId };
  const missing = Object.entries(fields).filter(([, value]) => typeof value !== 'string' || !value).map(([name]) => name);
  if (missing.length) {
    throw protocolError('INVALID_ARGUMENT', `幂等查找键缺少必要组成部分：${missing.join(', ')}。`, { missing }, 400);
  }
  return createHash('sha256').update(Object.values(fields).join('\u0000'), 'utf8').digest('hex');
}

function normalizeRequestId(value, field) {
  if (value === undefined || value === null || value === '') return '';
  if (typeof value !== 'string') throw protocolError('INVALID_ARGUMENT', `${field} 必须是字符串。`, { field }, 400);
  const text = value.trim();
  if (!text) return '';
  if (text.length > 200) throw protocolError('INVALID_ARGUMENT', `${field} 长度不能超过 200 个字符。`, { field, length: text.length }, 400);
  return text;
}

/** 取出稳定请求 ID，并把它从下发给宿主的参数里剥掉。 */
function extractRequestId(input, options = {}) {
  const source = input && typeof input === 'object' && !Array.isArray(input) ? input : {};
  const fromInput = IDEMPOTENCY_INPUT_KEYS.map((field) => (Object.hasOwn(source, field) ? normalizeRequestId(source[field], field) : ''));
  const fromOptions = normalizeRequestId(options?.requestId, 'requestId');
  const unique = [...new Set([...fromInput, fromOptions].filter(Boolean))];
  if (unique.length > 1) {
    throw protocolError('INVALID_ARGUMENT', 'requestId 与 idempotencyKey 不一致，无法确定稳定请求 ID。', {
      requestId: fromInput[0] || '', idempotencyKey: fromInput[1] || '', optionRequestId: fromOptions,
    }, 400);
  }
  const payload = { ...source };
  for (const field of IDEMPOTENCY_INPUT_KEYS) delete payload[field];
  return { requestId: unique[0] || '', payload };
}

// ── 结算与超时 ──────────────────────────────────────────────────────────
/** 命令已有结论时，直接给出已记账的结论（绝不重跑宿主操作）。 */
function settledOutcome(command) {
  const status = command?.status;
  if (status === COMMAND_STATUS.COMPLETED) return { resolve: true, value: command.result };
  if (status === COMMAND_STATUS.FAILED || status === COMMAND_STATUS.CANCELLED) {
    return { resolve: false, error: command.error || protocolError('COMMAND_FAILED', 'Command failed.', { commandId: command.commandId }) };
  }
  if (status === COMMAND_STATUS.UNKNOWN) {
    const reconciled = command.reconciled;
    if (reconciled && reconciled.decision === 'accept') {
      return reconciled.status === COMMAND_STATUS.COMPLETED
        ? { resolve: true, value: reconciled.result }
        : { resolve: false, error: reconciled.error || command.error || protocolError('COMMAND_FAILED', 'Command failed.', { commandId: command.commandId }) };
    }
    if (reconciled && reconciled.decision === 'abandon') {
      // 对账结论是"宿主确认没执行"：明确告诉后来者这次写入没有发生，不要重放。
      return { resolve: false, error: protocolError('COMMAND_ABANDONED', '该命令已确认未被宿主执行。', {
        commandId: command.commandId, reason: reconciled.reason, replay: false,
      }) };
    }
    return { resolve: false, error: command.error || protocolError('COMMAND_TIMEOUT', '命令结论未知。', { commandId: command.commandId, replay: false }) };
  }
  return null;
}

/** 结算全部等待方：同一条命令可能被幂等复用多次，每个调用方都要拿到同一个结论。 */
function settleCommand(command) {
  const waiters = Array.isArray(command.waiters) ? command.waiters : [];
  command.waiters = [];
  const outcome = settledOutcome(command);
  for (const waiter of waiters) {
    clearTimeout(waiter.timer);
    try {
      if (!outcome || outcome.resolve) waiter.resolve(outcome ? outcome.value : command.result);
      else waiter.reject(outcome.error);
    } catch { /* 等待方自己的回调出错不影响其他等待方 */ }
  }
}

/**
 * 超时迁移：只在 queued / dispatched 上生效。
 * 已经有结论的命令（completed / failed / cancelled / unknown）超时不得改写。
 */
function expireCommand(command, effective) {
  if (command.status === COMMAND_STATUS.QUEUED) {
    command.status = COMMAND_STATUS.CANCELLED;
    command.cancelledAt = nowIso();
    command.timedOutAt = command.cancelledAt;
    command.timeoutPhase = 'queued';
    command.error = {
      code: 'COMMAND_TIMEOUT',
      message: `命令在队列里等了 ${effective}ms 仍没人领取，已作废，绝不会再派发。`,
      details: { phase: 'queued', commandId: command.commandId, replay: false, status: COMMAND_STATUS.CANCELLED },
    };
  } else if (command.status === COMMAND_STATUS.DISPATCHED) {
    command.status = COMMAND_STATUS.UNKNOWN;
    command.timedOutAt = nowIso();
    command.timeoutPhase = 'dispatched';
    command.error = {
      code: 'COMMAND_TIMEOUT',
      message: `命令已派发但 ${effective}ms 内没有回执；执行状态未知，写锁保持，不会重放。`,
      details: { phase: 'dispatched', commandId: command.commandId, replay: false, status: COMMAND_STATUS.UNKNOWN, writeLockRetained: true },
    };
  } else {
    return;
  }
  settleCommand(command);
}

// ── 在途命令 ────────────────────────────────────────────────────────────
/**
 * 某个会话有没有"已发给加载项但还没回传"的命令。
 * ignoreGrace 为 true 时不看宽限期（加载项来取命令时用，避免卡死）。
 * unknown 状态不受宽限期限制：结论没对账之前，谁都不能再往这个会话派新命令。
 */
export function sessionInFlightCommand(store, session, options = {}) {
  const commandId = String(session?.inFlightCommandId || '');
  if (!commandId) return null;
  const command = store.commands.get(commandId);
  if (!command || !commandHoldsWriteLock(command)) return null;
  if (command.status === COMMAND_STATUS.UNKNOWN) return command;
  const startedAt = Date.parse(command.deliveredAt || command.createdAt || 0);
  if (!options.ignoreGrace && (!startedAt || Date.now() - startedAt > config.sessionInFlightGraceMs)) return null;
  return command;
}

// ── 会话对外形态 ────────────────────────────────────────────────────────
function sessionDocumentFlags(session) {
  const identity = session.documentIdentity || {};
  const fullPath = String(identity.fullPath || identity.url || session.documentKey || '').trim();
  const documentName = String(session.documentName || identity.name || '').trim();
  return { emptyDocumentName: !documentName, emptyDocumentPath: !fullPath, documentPath: fullPath };
}

function sessionAvailability(session) {
  if (session.status === 'online') return { availability: 'executable', executable: true, displayStatus: '当前可执行' };
  if (session.binding) return { availability: 'waiting_for_document', executable: false, displayStatus: '等待切回绑定文档' };
  return { availability: 'offline', executable: false, displayStatus: '离线' };
}

/** 命令通道是否通畅。加载项长时间不来取命令，说明面板没开。 */
function commandPumpStatus(store, session) {
  const lastPollMs = Date.parse(session?.lastCommandPollAt || 0);
  const registeredMs = Date.parse(session?.sessionStartedAt || session?.registeredAt || 0);
  const now = Date.now();
  const inFlight = sessionInFlightCommand(store, session);
  if (inFlight) {
    return {
      state: 'busy', active: true, lastPollAt: session.lastCommandPollAt || null,
      pollAgeMs: lastPollMs ? now - lastPollMs : null,
      inFlightCommandId: inFlight.commandId, reason: 'COMMAND_IN_FLIGHT',
    };
  }
  if (!session?.commandPollSeen && registeredMs && now - registeredMs > config.commandPumpGraceMs) {
    return { state: 'inactive', active: false, lastPollAt: null, pollAgeMs: now - registeredMs, reason: 'NO_COMMAND_POLL' };
  }
  if (lastPollMs && now - lastPollMs > config.commandPumpStaleMs) {
    return { state: 'stale', active: false, lastPollAt: session.lastCommandPollAt, pollAgeMs: now - lastPollMs, reason: 'COMMAND_POLL_STALE' };
  }
  if (lastPollMs) return { state: 'active', active: true, lastPollAt: session.lastCommandPollAt, pollAgeMs: now - lastPollMs, reason: '' };
  return { state: 'unknown', active: null, lastPollAt: null, pollAgeMs: null, reason: 'COMMAND_POLL_UNKNOWN' };
}

export function publicSession(store, session) {
  return {
    sessionId: session.sessionId,
    host: session.host,
    documentName: session.documentName,
    documentKey: session.documentKey,
    documentIdentity: session.documentIdentity || null,
    status: session.status,
    ...sessionAvailability(session),
    registeredAt: session.registeredAt,
    lastSeenAt: session.lastSeenAt,
    activeContext: session.activeContext,
    operationScope: session.operationScope || { mode: 'document' },
    capabilities: session.capabilities,
    clientVersion: session.clientVersion || '',
    clientBuild: session.clientBuild || '',
    binding: session.binding,
    commandQueueLength: Array.isArray(session.queue) ? session.queue.length : 0,
    commandPump: commandPumpStatus(store, session),
    ...sessionDocumentFlags(session),
  };
}

// ── 离线清理 ────────────────────────────────────────────────────────────
/** 太久没心跳的会话标为离线；太久没动的直接删掉。有在途命令的会话不动。 */
export function pruneOfflineSessions(store) {
  const now = Date.now();
  const offline = [];
  for (const [sessionId, session] of store.sessions.entries()) {
    const age = now - sessionLastSeenMs(session);
    const inFlight = sessionInFlightCommand(store, session);
    if (age > config.sessionRetainOfflineMs && !inFlight) {
      store.sessions.delete(sessionId);
      continue;
    }
    if (age > config.sessionOfflineMs && !inFlight) session.status = 'offline';
    if (inFlight && age > config.sessionOfflineMs) session.status = 'online';
    if (session.status !== 'online') offline.push(session);
  }
  offline.sort((a, b) => sessionLastSeenMs(b) - sessionLastSeenMs(a));
  for (const session of offline.slice(Math.max(0, config.maxOfflineSessions))) {
    store.sessions.delete(session.sessionId);
  }
}

// ── 命令队列 ────────────────────────────────────────────────────────────
/** 工具参数里带上当前作用域（选区 or 整篇文档）。 */
function commandInputWithScope(session, toolName, input = {}) {
  const scope = session.operationScope?.mode === 'selection' ? session.operationScope : { mode: 'document' };
  const next = { ...input, operationScope: scope };
  const context = session.activeContext || {};
  if (toolName.startsWith('et.')) {
    if (!next.address && context.address) next.address = context.address;
    if (!next.sheetName && context.sheetName) next.sheetName = context.sheetName;
  }
  if (toolName.startsWith('wpp.')) {
    if (next.start === undefined && Number.isFinite(Number(context.start))) next.start = Number(context.start);
    if (next.end === undefined && Number.isFinite(Number(context.end))) next.end = Number(context.end);
  }
  return next;
}

/**
 * 命令的目标文档身份。
 *
 * 加载项是按宿主进程跑的，一个 WPS 表格进程里可能同时开着好几个工作簿，
 * 而读写代码取的是"当前活动工作簿"。所以命令必须自带"这条命令是给哪个文档的"，
 * 加载项执行前拿它核对自己的活动文档，对不上就拒绝执行。
 * 没有这个字段，写授权会被执行到同一进程里另一个（可能未绑定的）文档上。
 *
 * 调用方传进来的同名参数一律被覆盖：目标身份只能由会话决定。
 */
function commandTarget(session) {
  return {
    sessionId: session.sessionId,
    host: session.host,
    documentName: session.documentName || '',
    documentKey: session.documentKey || '',
    documentIdentity: session.documentIdentity || null,
  };
}

/**
 * 命令入队。
 *
 * 带稳定请求 ID 时走幂等：相同键 + 相同载荷复用既有命令（结果或在途状态），
 * 相同键 + 不同载荷直接拒绝，绝不静默重放写操作。
 * 幂等保障只存在于本进程内存：进程重启后同一个请求号会被当成新请求。
 */
export function enqueueCommand(store, session, toolName, input = {}, options = {}) {
  const { requestId, payload } = extractRequestId(input, options);
  const authScope = normalizeText(options?.authScope);
  let key = '';
  let scopeKey = '';
  let digest = '';
  if (requestId) {
    if (!authScope) {
      throw protocolError('INVALID_ARGUMENT', '带 requestId 的请求必须同时提供授权域（authScope），否则幂等键无法绑定授权范围。', { requestId }, 400);
    }
    digest = canonicalRequestDigest(payload);
    const identity = {
      authScope,
      sessionId: session.sessionId,
      documentKey: canonicalDocumentKey(documentKeyFor(session)),
      toolName,
      requestId,
    };
    key = buildIdempotencyKey({ ...identity, digest });
    scopeKey = buildIdempotencyScopeKey(identity);
    const record = dedupeMap(store).get(scopeKey);
    if (record) {
      if (record.digest !== digest) {
        throw protocolError('IDEMPOTENCY_CONFLICT', '同一个请求号已经用于另一份不同的参数；为避免重复写入，已拒绝本次调用。', {
          requestId, toolName, sessionId: identity.sessionId, documentKey: identity.documentKey,
        });
      }
      const existing = store.commands.get(record.commandId);
      if (!existing) {
        throw protocolError('IDEMPOTENCY_RESULT_EVICTED', '该请求号对应的结果已按保留策略淘汰，无法确认上一次是否已写入；请先核实文档状态，不要直接重放。', {
          requestId, toolName, sessionId: identity.sessionId, documentKey: identity.documentKey,
        });
      }
      existing.dedupeHits = (existing.dedupeHits || 0) + 1;
      return existing;
    }
  }
  const commandId = randomUUID();
  const target = commandTarget(session);
  const command = {
    commandId,
    sessionId: session.sessionId,
    toolName,
    // 目标身份放在最后覆盖：调用方不能通过参数把命令指向别的文档。
    input: { ...commandInputWithScope(session, toolName, payload), __wpsConnectorTarget: target },
    status: COMMAND_STATUS.QUEUED,
    createdAt: nowIso(),
    enqueuedAtMs: Date.now(),
    // 回执身份校验和对账都靠它：命令是给哪个文档的，必须在派发时定死。
    target: { ...target, documentKey: canonicalDocumentKey(documentKeyFor(session)) },
    waiters: [],
    lateReceipts: [],
    ...(key ? { dedupe: { key, scopeKey, digest, requestId, authScope } } : {}),
  };
  pruneCommands(store);
  store.commands.set(commandId, command);
  session.queue.push(commandId);
  if (key) {
    dedupeMap(store).set(scopeKey, {
      key: scopeKey,
      idempotencyKey: key,
      digest,
      commandId,
      createdAt: command.createdAt,
      bytes: Buffer.byteLength(JSON.stringify({ key: scopeKey, idempotencyKey: key, digest, commandId, createdAt: command.createdAt }), 'utf8'),
    });
  }
  // 同会话单消费者：只唤醒一个长轮询等待者，别的等待者继续等下一条命令。
  const waiters = store.waiters?.get(session.sessionId);
  if (waiters && waiters.size) {
    const [wake] = waiters;
    waiters.delete(wake);
    if (!waiters.size) store.waiters.delete(session.sessionId);
    wake();
  }
  return command;
}

/**
 * Wait until a command becomes available for this session or waitMs elapses.
 * Registers the waiter before re-checking the queue so an enqueue in between cannot be lost.
 * options.signal：客户端断开时立刻撤销等待者，绝不把命令派给已经死掉的连接。
 */
export function waitForNextCommand(store, session, waitMs, options = {}) {
  const effective = Math.min(Math.max(Number(waitMs) || 0, 0), 25000);
  if (!effective) return Promise.resolve(takeNextCommand(store, session));
  const signal = options?.signal || null;
  return new Promise((resolve) => {
    let done = false;
    let timer = null;
    let onAbort = null;
    const wake = () => {
      if (done) return;
      const taken = takeNextCommand(store, session);
      if (taken.command) {
        const enqueuedAtMs = Number(store.commands.get(taken.command.commandId)?.enqueuedAtMs || 0);
        if (enqueuedAtMs) recordPollMetric(store, 'wakeLatencyMs', Date.now() - enqueuedAtMs);
      }
      finish(taken);
    };
    const cleanup = () => {
      clearTimeout(timer);
      const set = store.waiters?.get(session.sessionId);
      if (set) { set.delete(wake); if (!set.size) store.waiters.delete(session.sessionId); }
      if (signal && onAbort) { try { signal.removeEventListener('abort', onAbort); } catch { /* 忽略 */ } }
    };
    const finish = (taken) => {
      if (done) return;
      done = true;
      cleanup();
      if (taken?.aborted) recordPollMetric(store, 'aborted');
      else if (taken?.waitTimedOut) recordPollMetric(store, 'timedOut');
      else if (taken?.command) recordPollMetric(store, 'waited');
      resolve(taken);
    };
    if (signal?.aborted) { finish({ command: null, aborted: true }); return; }
    let set = store.waiters?.get(session.sessionId);
    if (!set) { set = new Set(); store.waiters.set(session.sessionId, set); }
    set.add(wake);
    timer = setTimeout(() => finish({ command: null, waitTimedOut: true }), effective);
    if (signal) {
      onAbort = () => finish({ command: null, aborted: true });
      try { signal.addEventListener('abort', onAbort, { once: true }); } catch { onAbort = null; }
    }
    const taken = takeNextCommand(store, session);
    if (taken.command || taken.busy) finish(taken);
  });
}

/**
 * 把"已经标记派发、但响应一个字节都没写出去"的命令放回队列。
 * 只在调用方能证明客户端没收到响应时使用；任何不确定都保持 dispatched，
 * 让它按既有规则超时成 unknown 并保留写锁。
 */
export function requeueDispatchedCommand(store, session, commandId) {
  const command = store.commands.get(commandId);
  if (!command) return false;
  if (command.status !== COMMAND_STATUS.DISPATCHED) return false;
  if (command.cancelRequested) return false;
  if (settledOutcome(command)) return false;
  if (command.result || command.error || command.lateResult) return false;
  if (session.inFlightCommandId !== commandId) return false;
  command.status = COMMAND_STATUS.QUEUED;
  command.deliveredAt = null;
  command.requeuedAt = nowIso();
  command.requeueCount = (Number(command.requeueCount) || 0) + 1;
  session.inFlightCommandId = null;
  session.queue.unshift(commandId);
  recordPollMetric(store, 'requeued');
  return true;
}

/**
 * 等加载项回传结果。
 * - 命令已有结论：直接返回已记账的结论（幂等复用，绝不重跑宿主操作）。
 * - 排队中没人领：超时 → cancelled。
 * - 已派发没回执：超时 → unknown，写锁保留。
 */
export function waitForCommand(command, timeoutMs = config.commandTimeoutMs) {
  return new Promise((resolve, reject) => {
    const effective = Number.isFinite(Number(timeoutMs)) && Number(timeoutMs) > 0 ? Number(timeoutMs) : config.commandTimeoutMs;
    const settled = settledOutcome(command);
    if (settled) {
      if (settled.resolve) resolve(settled.value);
      else reject(settled.error);
      return;
    }
    const waiter = { resolve, reject, timer: null };
    waiter.timer = setTimeout(() => expireCommand(command, effective), effective);
    if (!Array.isArray(command.waiters)) command.waiters = [];
    command.waiters.push(waiter);
  });
}

export function publicCommand(command) {
  return {
    commandId: command.commandId,
    sessionId: command.sessionId,
    toolName: command.toolName,
    status: command.status,
    createdAt: command.createdAt,
    deliveredAt: command.deliveredAt || null,
    completedAt: command.completedAt || null,
    cancelledAt: command.cancelledAt || null,
    timedOutAt: command.timedOutAt || null,
    ageMs: Date.now() - Date.parse(command.createdAt || nowIso()),
    idempotencyKey: command.dedupe?.key || null,
    dedupeHits: command.dedupeHits || 0,
    lateReceiptCount: Array.isArray(command.lateReceipts) ? command.lateReceipts.length : 0,
    holdsWriteLock: commandHoldsWriteLock(command),
    reconciled: command.reconciled
      ? { decision: command.reconciled.decision, status: command.reconciled.status, at: command.reconciled.at }
      : null,
    error: command.error ? { code: command.error.code || 'COMMAND_FAILED', message: command.error.message || String(command.error) } : null,
  };
}

export function commandDebugSummary(store) {
  const all = [...store.commands.values()].sort((a, b) => Date.parse(b.createdAt || 0) - Date.parse(a.createdAt || 0));
  const active = all.filter((command) => commandIsActive(command));
  const locked = all.filter((command) => commandHoldsWriteLock(command));
  const byStatus = all.reduce((acc, command) => { acc[command.status] = (acc[command.status] || 0) + 1; return acc; }, {});
  return {
    total: all.length,
    activeCount: active.length,
    writeLockCount: locked.length,
    byStatus,
    active: active.map(publicCommand),
    writeLocked: locked.map(publicCommand),
    recent: all.slice(0, 20).map(publicCommand),
  };
}

// ── 会话增删改查 ────────────────────────────────────────────────────────
/**
 * 加载项注册或重新注册一个文档会话。
 * 同一个宿主 + 同一个文档只保留一个会话，旧会话（换了会话号的）会被清掉。
 */
export function registerSession(store, body = {}, options = {}) {
  const sessionId = body.sessionId || randomUUID();
  const previous = store.sessions.get(sessionId);
  const session = {
    sessionId,
    host: normalizeHost(body.host),
    documentName: body.documentName || '',
    documentKey: canonicalDocumentKey(body.documentKey),
    documentIdentity: body.documentIdentity || null,
    status: 'online',
    registeredAt: previous?.registeredAt || nowIso(),
    sessionStartedAt: nowIso(),
    lastSeenAt: nowIso(),
    activeContext: body.activeContext || null,
    operationScope: previous?.operationScope || { mode: 'document' },
    capabilities: body.capabilities || [],
    clientVersion: body.clientVersion || previous?.clientVersion || '',
    clientBuild: body.clientBuild || previous?.clientBuild || '',
    queue: previous?.queue || [],
    inFlightCommandId: previous?.inFlightCommandId || '',
    binding: previous?.binding || null,
    clientId: body.clientId || previous?.clientId || '',
    commandPollSeen: false,
    lastCommandPollAt: null,
    lastCommandCompletedAt: null,
  };
  if (!session.documentKey) session.documentKey = documentKeyFor(session);
  if (session.documentKey && !options.preserveOtherSessions) {
    for (const [existingId, existing] of store.sessions.entries()) {
      if (existingId !== sessionId && existing.host === session.host && existing.documentKey === session.documentKey) {
        store.sessions.delete(existingId);
      }
    }
  }
  store.sessions.set(sessionId, session);
  return session;
}

/** 加载项心跳：刷新在线状态和当前选区等上下文。 */
export function heartbeatSession(store, session, body = {}) {
  session.status = 'online';
  session.lastSeenAt = nowIso();
  session.activeContext = body.activeContext || session.activeContext;
  session.clientVersion = body.clientVersion || session.clientVersion || '';
  session.clientBuild = body.clientBuild || session.clientBuild || '';
  if (body.clientId) session.clientId = body.clientId;
  if (body.documentIdentity || body.documentName || body.documentPath || body.host) {
    session.documentIdentity = body.documentIdentity || session.documentIdentity;
    session.documentName = body.documentName || session.documentName;
    session.host = normalizeHost(body.host || session.host);
    session.documentKey = documentKeyFor(session);
  }
  return session;
}

/**
 * 加载项上报"我现在还开着哪些文档"。
 *
 * 加载项是按宿主进程运行的，一个 WPS 表格进程可能同时开着好几个工作簿。
 * 之前只有"当前活跃文档"会被注册，同一个进程里另外几个文档在面板上看不到；
 * 文档关掉以后会话也一直留着，面板会把已经关掉的文件继续列成"在线"。
 * 这里用客户端上报的存活清单对齐：清单外的会话直接删掉，清单内的补登记。
 *
 * 返回值告诉加载项每个文档对上了哪个会话号——面板按会话号显示，编号变了显示会跳。
 */
export function reconcileSessions(store, body = {}) {
  const clientId = typeof body.clientId === 'string' ? normalizeText(body.clientId) : '';
  const hostText = typeof body.host === 'string' ? normalizeText(body.host) : '';
  const host = hostText ? normalizeHost(hostText) : '';
  // 缺失宿主或清单时不能确定作用域，绝不把无效输入当成空清单。
  if (!['et', 'wpp', 'excel', 'word'].includes(host) || !Array.isArray(body.documents)) {
    return { sessions: [], removed: [] };
  }
  const documents = body.documents;
  let complete = true;
  const seen = new Set();
  const sessions = [];

  for (const document of documents) {
    if (!document || typeof document !== 'object' || typeof document.documentKey !== 'string') {
      complete = false;
      continue;
    }
    const documentKey = canonicalDocumentKey(document.documentKey);
    if (!documentKey || (document.sessionId != null && (typeof document.sessionId !== 'string' || !document.sessionId.trim()))) {
      complete = false;
      continue;
    }
    const sessionId = document.sessionId || `wps-${host}-${hashKey(documentKey)}`;
    if (seen.has(sessionId)) { complete = false; continue; }
    seen.add(sessionId);
    const existing = store.sessions.get(sessionId);
    // ID 冲突并不能证明所有权：不得刷新、覆盖或删除其他客户端/宿主的会话。
    if (existing && (existing.host !== host || normalizeText(existing.clientId) !== clientId)) {
      complete = false;
      continue;
    }
    // 会话号是按文档键算出来的，正常情况下同一个会话号一定对应同一个文档。
    // 万一对不上（文档键变了但会话号没变），宁可当新会话登记，别把旧文档的状态带到新文档上。
    const reusable = existing && canonicalDocumentKey(existing.documentKey) === documentKey;
    if (existing && !reusable && !clientId) { complete = false; continue; }
    if (existing && !reusable) store.sessions.delete(sessionId);
    let session;
    if (reusable) {
      // 已经在册的会话只做刷新，不重新登记：
      // registerSession 会把 commandPollSeen / lastCommandPollAt 清空，
      // 加载项每几秒报一次清单，命令通道状态会被反复重置。
      session = existing;
      session.host = host;
      session.documentName = document.documentName || session.documentName || '';
      session.documentIdentity = document.documentIdentity || session.documentIdentity || null;
      session.documentKey = documentKey;
      session.capabilities = document.capabilities || session.capabilities || [];
      if (body.clientVersion) session.clientVersion = body.clientVersion;
      if (body.clientBuild) session.clientBuild = body.clientBuild;
      if (clientId) session.clientId = clientId;
      session.status = 'online';
      session.lastSeenAt = nowIso();
    } else {
      session = registerSession(store, {
        sessionId,
        host,
        documentName: document.documentName || '',
        documentKey,
        documentIdentity: document.documentIdentity || null,
        capabilities: document.capabilities || [],
        clientVersion: body.clientVersion,
        clientBuild: body.clientBuild,
        clientId,
      }, { preserveOtherSessions: true });
      session.status = 'online';
      session.lastSeenAt = nowIso();
    }
    session.binding = findBindingByDocumentKey(store, session) || null;
    sessions.push(publicSession(store, session));
  }

  // 只有完整清单且同时匹配非空 clientId 与 host 才能证明清理范围。
  // 旧客户端仍可刷新/登记，但无法识别归属的遗留会话只能靠离线过期清理。
  const stale = [];
  if (clientId && complete) for (const [sessionId, session] of store.sessions.entries()) {
    if (!seen.has(sessionId) && session.host === host && session.clientId === clientId) stale.push(sessionId);
  }
  for (const sessionId of stale) store.sessions.delete(sessionId);

  return { sessions, removed: stale };
}

/** 与加载项侧 wpsConnectorHash 同算法，保证两边算出的会话号一致。 */
function hashKey(text) {
  let hash = 2166136261;
  for (let i = 0; i < text.length; i += 1) {
    hash ^= text.charCodeAt(i);
    hash = Math.imul(hash, 16777619);
  }
  return (hash >>> 0).toString(36);
}

function findBindingByDocumentKey(store, session) {
  const key = canonicalDocumentKey(documentKeyFor(session));
  return (store.bindings?.bindings || []).find(
    (binding) => canonicalDocumentKey(binding.documentKey) === key,
  ) || null;
}

/** 加载项来取下一条命令。 */
export function takeNextCommand(store, session) {
  // Command polling is transport activity, not proof that the document is still open.
  // Only registerSession / heartbeatSession may refresh online status and lastSeenAt.
  session.commandPollSeen = true;
  session.lastCommandPollAt = nowIso();
  if (sessionInFlightCommand(store, session, { ignoreGrace: true })) {
    return { command: null, busy: true };
  }
  while (session.queue.length) {
    const commandId = session.queue.shift();
    const command = store.commands.get(commandId);
    // 排队期间可能已超时、取消或被清理，绝不能再交给加载项执行。
    if (!command || command.status !== COMMAND_STATUS.QUEUED || command.cancelRequested) continue;
    command.status = COMMAND_STATUS.DISPATCHED;
    command.deliveredAt = nowIso();
    session.inFlightCommandId = command.commandId;
    return { command: { commandId, toolName: command.toolName, input: command.input } };
  }
  return { command: null };
}

function assertReceiptIdentity(command, body) {
  const sessionId = normalizeText(body?.sessionId);
  if (sessionId && sessionId !== command.sessionId) {
    throw protocolError('COMMAND_SESSION_MISMATCH', '回执声明的会话与命令所属会话不一致。', { commandId: command.commandId, expected: command.sessionId, actual: sessionId });
  }
  const documentKey = normalizeText(body?.documentKey);
  if (documentKey && canonicalDocumentKey(documentKey) !== command.target?.documentKey) {
    throw protocolError('COMMAND_DOCUMENT_MISMATCH', '回执声明的文档与命令目标文档不一致。', {
      commandId: command.commandId, expected: command.target?.documentKey || '', actual: canonicalDocumentKey(documentKey),
    });
  }
  const toolName = normalizeText(body?.toolName);
  if (toolName && toolName !== command.toolName) {
    throw protocolError('COMMAND_TOOL_MISMATCH', '回执声明的工具与命令不一致。', { commandId: command.commandId, expected: command.toolName, actual: toolName });
  }
}

/** 迟到回执独立记账：只登记，不改写已经返回给调用方的结论，也不自动放锁。 */
function recordLateReceipt(command, body, digest, at) {
  if (!Array.isArray(command.lateReceipts)) command.lateReceipts = [];
  const ok = body?.ok !== false;
  command.lateReceipts.push({
    digest,
    at,
    ok,
    result: ok ? (body?.result ?? null) : null,
    error: ok ? null : (body?.error || { code: 'COMMAND_FAILED', message: 'Command failed.' }),
  });
  // 内存兜底：一条卡住的命令不该被无限多条回执撑爆。
  if (command.lateReceipts.length > 5) command.lateReceipts.splice(0, command.lateReceipts.length - 5);
  command.lateResult = true;
  command.lateResultAt = at;
}

/**
 * 加载项回传命令结果。
 *
 * 回执只允许重送同一份：同一份重送直接返回已记账结论（宿主写操作不会重跑），
 * 不同内容的回执一律拒绝。
 * 迟到回执（命令已 unknown / cancelled）只进独立账本，不覆盖既有状态。
 */
export function submitReceipt(store, command, body = {}) {
  if (!command) throw protocolError('COMMAND_NOT_FOUND', 'Command not found.', {}, 404);
  assertReceiptIdentity(command, body);
  const digest = canonicalRequestDigest(body ?? {});
  const previous = command.receipt;
  if (previous) {
    if (previous.digest !== digest) {
      throw protocolError('RECEIPT_CONFLICT', '这条命令已经收到过一份内容不同的回执；只允许重送同一份回执，宿主写操作不会重跑。', {
        commandId: command.commandId, status: command.status, firstReceiptAt: previous.at,
      });
    }
    return { status: previous.status, duplicate: true, late: Boolean(previous.late) };
  }
  const at = nowIso();
  const status = command.status;
  if (status === COMMAND_STATUS.UNKNOWN || status === COMMAND_STATUS.CANCELLED) {
    recordLateReceipt(command, body, digest, at);
    command.receipt = { digest, at, late: true, status };
    return { status, duplicate: false, late: true };
  }
  if (status === COMMAND_STATUS.QUEUED) {
    // 从没派发过的命令却收到回执：宿主不可能执行过它。必须立刻作废，
    // 否则它之后还会被派发出去，造成同一次写操作执行两遍。
    command.status = COMMAND_STATUS.CANCELLED;
    command.cancelledAt = at;
    command.error = {
      code: 'RECEIPT_WITHOUT_DISPATCH',
      message: '命令尚未派发就收到了回执；命令已作废，不会再派发。',
      details: { commandId: command.commandId, replay: false },
    };
    recordLateReceipt(command, body, digest, at);
    command.receipt = { digest, at, late: true, status: command.status };
    settleCommand(command);
    return { status: command.status, duplicate: false, late: true };
  }
  if (status !== COMMAND_STATUS.DISPATCHED) {
    throw protocolError('RECEIPT_NOT_ACCEPTED', `命令已处于 ${status} 状态，不再接受回执。`, { commandId: command.commandId, status });
  }
  const session = store.sessions.get(command.sessionId);
  command.completedAt = at;
  if (session) {
    session.lastCommandCompletedAt = at;
    if (session.inFlightCommandId === command.commandId) session.inFlightCommandId = '';
    session.status = 'online';
    session.lastSeenAt = at;
  }
  if (command.cancelRequested) {
    command.status = COMMAND_STATUS.CANCELLED;
    command.cancelledAt = at;
    command.error = command.error || { code: 'TABLE_SYNC_CANCELLED', message: '命令所属的表格插入已取消。' };
  } else if (body.ok === false) {
    command.status = COMMAND_STATUS.FAILED;
    command.error = body.error || { code: 'COMMAND_FAILED', message: 'Command failed.' };
  } else {
    command.status = COMMAND_STATUS.COMPLETED;
    command.result = body.result || {};
  }
  command.retainedBytes = undefined;
  command.receipt = { digest, at, late: false, status: command.status };
  settleCommand(command);
  return { status: command.status, duplicate: false, late: false };
}

/** 兼容旧调用方：只回状态字符串。 */
export function completeCommand(store, command, body = {}) {
  return submitReceipt(store, command, body).status;
}

function releaseWriteLock(store, command, at) {
  const session = store.sessions.get(command.sessionId);
  if (session && session.inFlightCommandId === command.commandId) session.inFlightCommandId = '';
  command.reconciledAt = at;
}

/**
 * 迟到回执显式对账。
 *
 * 只有 unknown 状态的命令需要对账。对账不会把命令改写成 completed / failed——
 * 那个结论已经返回给调用方了；它只记录"经核实，宿主那次执行的结果是 X"，
 * 并在核实通过后释放写锁。
 * accept 之前必须确认会话还在、且仍指向命令原来的文档，否则宁可继续锁着。
 */
export function reconcileLateReceipt(store, command, body = {}) {
  if (!command) throw protocolError('COMMAND_NOT_FOUND', 'Command not found.', {}, 404);
  if (command.status !== COMMAND_STATUS.UNKNOWN) {
    throw protocolError('RECONCILE_NOT_APPLICABLE', `只有 unknown 状态的命令需要对账，当前是 ${command.status}。`, { commandId: command.commandId, status: command.status });
  }
  if (command.reconciled) {
    throw protocolError('RECONCILE_ALREADY_DONE', '这条命令已经对过账了。', { commandId: command.commandId, decision: command.reconciled.decision, at: command.reconciled.at });
  }
  const decision = normalizeText(body.decision);
  if (!['accept', 'abandon'].includes(decision)) {
    throw protocolError('INVALID_ARGUMENT', 'decision 必须是 accept 或 abandon。', { decision }, 400);
  }
  const reason = normalizeText(body.reason);
  const at = nowIso();
  if (decision === 'abandon') {
    if (!reason) throw protocolError('INVALID_ARGUMENT', 'abandon 必须给出 reason。', { commandId: command.commandId }, 400);
    // 宿主确认没执行：这条命令等同于从未落地，记成 cancelled，不留"可能写过"的模糊空间。
    command.reconciled = { decision, status: COMMAND_STATUS.CANCELLED, reason, at };
    releaseWriteLock(store, command, at);
    return { status: command.status, decision, reconciled: true, reconciledStatus: COMMAND_STATUS.CANCELLED, writeLockReleased: true };
  }
  const receipts = Array.isArray(command.lateReceipts) ? command.lateReceipts : [];
  const wanted = normalizeText(body.digest);
  const entry = wanted ? receipts.find((item) => item.digest === wanted) : receipts[receipts.length - 1];
  if (!entry) {
    throw protocolError('RECONCILE_RECEIPT_NOT_FOUND', '没有找到可对账的迟到回执。', { commandId: command.commandId, lateReceiptCount: receipts.length, requestedDigest: wanted });
  }
  const session = store.sessions.get(command.sessionId);
  if (!session) {
    throw protocolError('RECONCILE_SESSION_MISSING', '会话已不存在，无法确认迟到回执属于哪个文档；写锁保持不变。', { commandId: command.commandId, sessionId: command.sessionId });
  }
  const currentKey = canonicalDocumentKey(documentKeyFor(session));
  if (command.target?.documentKey && currentKey !== command.target.documentKey) {
    throw protocolError('RECONCILE_SESSION_MISMATCH', '会话现在指向的文档与命令目标不一致；写锁保持不变。', {
      commandId: command.commandId, expected: command.target.documentKey, actual: currentKey,
    });
  }
  const reconciledStatus = entry.ok ? COMMAND_STATUS.COMPLETED : COMMAND_STATUS.FAILED;
  command.reconciled = {
    decision,
    status: reconciledStatus,
    result: entry.ok ? (entry.result ?? {}) : null,
    error: entry.ok ? null : entry.error,
    reason,
    at,
    digest: entry.digest,
  };
  command.retainedBytes = undefined;
  releaseWriteLock(store, command, at);
  return { status: command.status, decision, reconciled: true, reconciledStatus, writeLockReleased: true };
}

/** 列出在线会话（可按会话号、文档键、宿主、是否已绑定筛选）。 */
export function listSessions(store, input = {}) {
  pruneOfflineSessions(store);
  const requested = input.__requestedBinding || null;
  let items = [...store.sessions.values()];
  const includeOffline = queryBool(input.includeOffline, false);
  const onlyOnline = queryBool(input.onlyOnline, false);
  const sessionId = normalizeText(input.sessionId);
  const documentKey = normalizeText(input.documentKey);
  if (sessionId) items = items.filter((session) => session.sessionId === sessionId);
  if (documentKey) items = items.filter((session) => session.documentKey === documentKey);
  if (onlyOnline || (!includeOffline && !sessionId && !documentKey)) {
    items = items.filter((session) => session.status === 'online');
  }
  if (input.onlyBound) items = items.filter((session) => Boolean(session.binding));
  if (input.host) {
    const host = normalizeHost(input.host);
    items = items.filter((session) => String(session.host || '').startsWith(host));
  }
  const score = (session) => {
    let s = 0;
    if (requested && session.binding) s += 5;
    if (session.status === 'online') s += 100;
    const flags = sessionDocumentFlags(session);
    if (!flags.emptyDocumentPath) s += 20;
    if (!flags.emptyDocumentName) s += 10;
    return s;
  };
  items.sort((a, b) => score(b) - score(a) || Date.parse(b.lastSeenAt || 0) - Date.parse(a.lastSeenAt || 0));
  return items.map((session) => publicSession(store, session));
}
