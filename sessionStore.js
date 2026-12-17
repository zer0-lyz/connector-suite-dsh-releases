// 会话与命令队列。
// 这是 DSH 与文档加载项之间的中间层：
//   DSH 调用工具 → 命令入队 → 加载项轮询取走 → 加载项在文档里执行 → 回传结果 → DSH 拿到结果
// 字段名与旧 bridge 保持一致，这样加载项不需要改代码就能继续工作。
import { randomUUID } from 'node:crypto';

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
};

// ── 状态（放在工厂里，方便测试时隔离）───────────────────────────────────
export function createStore() {
  return {
    sessions: new Map(),
    commands: new Map(),
    waiters: new Map(),
  };
}

/** Drop terminal commands that are no longer in flight, beyond TTL or count limits. */
export function pruneCommands(store) {
  const now = Date.now();
  const referenced = new Set();
  for (const session of store.sessions.values()) {
    if (session.inFlightCommandId) referenced.add(session.inFlightCommandId);
  }
  const terminal = [...store.commands.values()]
    .filter((command) => ['completed', 'failed', 'cancelled', 'timed_out'].includes(command.status) && !referenced.has(command.commandId))
    .sort((a, b) => Date.parse(a.completedAt || a.timedOutAt || a.createdAt || 0) - Date.parse(b.completedAt || b.timedOutAt || b.createdAt || 0));
  let kept = 0;
  for (const command of terminal) {
    const at = Date.parse(command.completedAt || command.lateResultAt || command.timedOutAt || command.createdAt || 0);
    const expired = Number.isFinite(at) && now - at > config.commandResultTtlMs;
    if (expired || kept >= config.maxRetainedCommands) store.commands.delete(command.commandId);
    else kept += 1;
  }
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

// ── 在途命令 ────────────────────────────────────────────────────────────
/**
 * 某个会话有没有"已发给加载项但还没回传"的命令。
 * ignoreGrace 为 true 时不看宽限期（加载项来取命令时用，避免卡死）。
 */
export function sessionInFlightCommand(store, session, options = {}) {
  const commandId = String(session?.inFlightCommandId || '');
  if (!commandId) return null;
  const command = store.commands.get(commandId);
  if (!command || !['delivered', 'timed_out'].includes(command.status)) return null;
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

export function enqueueCommand(store, session, toolName, input) {
  const commandId = randomUUID();
  const command = {
    commandId,
    sessionId: session.sessionId,
    toolName,
    // 目标身份放在最后覆盖：调用方不能通过参数把命令指向别的文档。
    input: { ...commandInputWithScope(session, toolName, input), __wpsConnectorTarget: commandTarget(session) },
    status: 'queued',
    createdAt: nowIso(),
  };
  pruneCommands(store);
  store.commands.set(commandId, command);
  session.queue.push(commandId);
  // Wake one long-poll waiter registered by the add-in's /commands/next request.
  const waiters = store.waiters?.get(session.sessionId);
  if (waiters) for (const wake of [...waiters]) wake();
  return command;
}

/**
 * Wait until a command becomes available for this session or waitMs elapses.
 * Registers the waiter before re-checking the queue so an enqueue in between cannot be lost.
 */
export function waitForNextCommand(store, session, waitMs) {
  const effective = Math.min(Math.max(Number(waitMs) || 0, 0), 25000);
  if (!effective) return Promise.resolve(takeNextCommand(store, session));
  return new Promise((resolve) => {
    let done = false;
    let timer = null;
    const wake = () => {
      if (done) return;
      finish(takeNextCommand(store, session));
    };
    const cleanup = () => {
      clearTimeout(timer);
      const set = store.waiters?.get(session.sessionId);
      if (set) { set.delete(wake); if (!set.size) store.waiters.delete(session.sessionId); }
    };
    const finish = (taken) => {
      if (done) return;
      done = true;
      cleanup();
      resolve(taken);
    };
    let set = store.waiters?.get(session.sessionId);
    if (!set) { set = new Set(); store.waiters.set(session.sessionId, set); }
    set.add(wake);
    timer = setTimeout(() => finish({ command: null, waitTimedOut: true }), effective);
    const taken = takeNextCommand(store, session);
    if (taken.command || taken.busy) finish(taken);
  });
}

/** 等加载项回传结果。超时按 COMMAND_TIMEOUT 抛出。 */
export function waitForCommand(command, timeoutMs = config.commandTimeoutMs) {
  return new Promise((resolve, reject) => {
    const effective = Number.isFinite(Number(timeoutMs)) && Number(timeoutMs) > 0 ? Number(timeoutMs) : config.commandTimeoutMs;
    const timer = setTimeout(() => {
      const phase = command.status === 'delivered' ? 'delivered' : 'queued';
      command.status = 'timed_out';
      command.timedOutAt = nowIso();
      command.timeoutPhase = phase;
      command.error = {
        code: 'COMMAND_TIMEOUT',
        message: phase === 'delivered'
          ? `Command was delivered but no result arrived within ${effective}ms; execution state is unknown and is not replayed.`
          : `Command waited in the queue for ${effective}ms without being picked up.`,
        details: { phase, commandId: command.commandId, replay: false },
      };
      // 已派发的命令可能仍在宿主执行，必须等回传后才释放在途位。
      reject(command.error);
    }, effective);
    command.resolve = (result) => { clearTimeout(timer); resolve(result); };
    command.reject = (error) => { clearTimeout(timer); reject(error); };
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
    timedOutAt: command.timedOutAt || null,
    ageMs: Date.now() - Date.parse(command.createdAt || nowIso()),
    error: command.error ? { code: command.error.code || 'COMMAND_FAILED', message: command.error.message || String(command.error) } : null,
  };
}

export function commandDebugSummary(store) {
  const all = [...store.commands.values()].sort((a, b) => Date.parse(b.createdAt || 0) - Date.parse(a.createdAt || 0));
  const active = all.filter((command) => ['queued', 'delivered'].includes(command.status));
  const byStatus = all.reduce((acc, command) => { acc[command.status] = (acc[command.status] || 0) + 1; return acc; }, {});
  return {
    total: all.length,
    activeCount: active.length,
    byStatus,
    active: active.map(publicCommand),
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
    if (!command || command.status !== 'queued' || command.cancelRequested) continue;
    command.status = 'delivered';
    command.deliveredAt = nowIso();
    session.inFlightCommandId = command.commandId;
    return { command: { commandId, toolName: command.toolName, input: command.input } };
  }
  return { command: null };
}

/** 加载项回传命令结果。 */
export function completeCommand(store, command, body = {}) {
  const late = command.status === 'timed_out';
  command.completedAt = nowIso();
  if (late) {
    command.lateResult = true;
    command.lateResultAt = command.completedAt;
  }
  const session = store.sessions.get(command.sessionId);
  if (session) {
    session.lastCommandCompletedAt = command.completedAt;
    if (session.inFlightCommandId === command.commandId) session.inFlightCommandId = '';
    session.status = 'online';
    session.lastSeenAt = command.completedAt;
  }
  if (command.cancelRequested || command.status === 'cancelled') {
    command.status = 'cancelled';
    command.error = command.error || { code: 'TABLE_SYNC_CANCELLED', message: '命令所属的表格插入已取消。' };
    command.reject?.(command.error);
    return command.status;
  }
  if (body.ok === false) {
    command.status = 'failed';
    command.error = body.error || { code: 'COMMAND_FAILED', message: 'Command failed.' };
    command.reject?.(command.error);
  } else {
    command.status = 'completed';
    command.result = body.result || {};
    command.resolve?.(command.result);
  }
  return command.status;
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
