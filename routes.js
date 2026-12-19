// bridge 的文档读写接口。路径、字段、错误码都照原版写，
// 这样加载项不改一行代码就能切过来，旧后台和新插件可以并存。
//
// 两条宿主通道共用同一套处理逻辑：
//   - DSH 自己的端口：/api/connector/<接口>（精确路径，逐条登记）
//   - 固定端口：直接用原版路径 /api/<接口>，加载项不用改
import { createServer } from 'node:http';
import { createServer as createHttpsServer } from 'node:https';
import { readFileSync } from 'node:fs';
import { randomBytes, timingSafeEqual } from 'node:crypto';

import {
  createStore, nowIso, queryBool, normalizeHost, documentKeyFor, publicSession,
  registerSession, heartbeatSession, heartbeatCommand, takeNextCommand, completeCommand, submitReceipt, reconcileLateReceipt,
  listSessions, commandDebugSummary, pruneOfflineSessions, reconcileSessions,
  waitForNextCommand, requeueDispatchedCommand, recordPollMetric, pollMetricsSnapshot,
} from './sessionStore.js';
import {
  loadBindings, persistBindings, persistAgentProviderState, removeBinding,
  findBindingForSession, upsertBinding, savedAgentThread, saveAgentThread,
  deleteAgentThread, normalizeAgentProvider,
} from './bindingStore.js';
import {
  statusForError, selectSession, dispatchToSession, dispatchToAgentSession, deepseekSessions, deepseekTool,
} from './toolRunner.js';
import { readSystemClipboard, writeSystemClipboard } from './clipboard.js';
import { handleAddinStatic, isStaticPath } from './addinStatic.js';
import { readCodexCatalog, invalidateCodexCatalog } from './codexCatalog.js';
import { readDeepseekCatalog } from './deepseekCatalog.js';

// connection.fetch 只接受 /api 下的精确路径，所以新接口统一挂在这个前缀下。
// 固定端口上同时提供原版路径（/api/sessions/...），加载项不用改。
export const ROUTE_PREFIX = '/api/connector';

// 原版 bridge 的面板地址。面板发请求时带的 origin 就是它。
const ADDIN_ORIGIN = 'http://127.0.0.1:3891';
const TRUSTED_HANDSHAKE_ORIGINS = new Set([
  'http://127.0.0.1:3891', 'http://localhost:3891',
  'http://127.0.0.1:40260', 'http://localhost:40260',
  'https://localhost:40261',
]);

function isLoopbackHostHeader(value, port) {
  const host = String(value || '').toLowerCase();
  return new Set([`127.0.0.1:${port}`, `localhost:${port}`, `[::1]:${port}`]).has(host);
}


// 插件自己的版本号。加载项的"检查更新"面板要显示它，
// 取 package.json 的 version，改版本号时不用再来这里改一遍。
export const PRODUCT_VERSION = (() => {
  try {
    const pkg = JSON.parse(readFileSync(new URL('./package.json', import.meta.url), 'utf8'));
    return String(pkg.version || '0.0.0');
  } catch {
    return '0.0.0';
  }
})();

// 每次启动生成一个随机标识。加载项先从固定端口取到它，再带着它访问。
// 只做基本防护，不替代系统权限。
let processToken = randomBytes(24).toString('hex');
export function resetToken() { processToken = randomBytes(24).toString('hex'); }

const CORS_HEADERS = {
  'access-control-allow-origin': '*',
  'access-control-allow-methods': 'GET,POST,DELETE,OPTIONS',
  // authorization 必须放行：taskpane 用 Bearer 传标识，不声明的话预检请求会被浏览器拦掉。
  'access-control-allow-headers': 'content-type, authorization, x-connector-token',
};

const json = (status, body) => new Response(JSON.stringify(body, null, 2), {
  status,
  headers: { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', ...CORS_HEADERS },
});

const sendError = (error) => json(statusForError(error), {
  ok: false,
  error: { code: error?.code || 'INTERNAL_ERROR', message: error?.message || String(error), details: error?.details || {} },
});

const notFound = (method, path) => json(404, { ok: false, error: { code: 'NOT_FOUND', message: `Route not found: ${method} ${path}`, details: {} } });

function tokenMatches(sent) {
  const a = Buffer.from(String(sent || ''));
  const b = Buffer.from(processToken);
  return a.length === b.length && timingSafeEqual(a, b);
}

const unauthorized = () => json(401, { ok: false, error: { code: 'UNAUTHORIZED', message: '访问标识缺失或不正确，请先调用 handshake', details: {} } });

/**
 * 宿主准入的状态码 → 错误码。503 表示宿主的安全检查本身没跑成（不可用或抛错），
 * 和"你就是没权限"要分开说，否则调用方会去查标识，而问题其实在宿主检查。
 */
function hostRejectionCode(status) {
  if (status === 401) return 'UNAUTHORIZED';
  if (status === 503) return 'HOST_AUTH_UNAVAILABLE';
  return 'FORBIDDEN';
}

/**
 * 取请求里的访问标识。
 * 两种写法等价：x-connector-token 头（WPS 面板）和 authorization: Bearer（Office taskpane）。
 * 两个加载项的代码都是原版写死的，只认其中一种会直接 401，所以这里两个都收。
 */
function requestToken(request) {
  const direct = request.headers.get('x-connector-token');
  if (direct) return direct;
  const authorization = String(request.headers.get('authorization') || '');
  const bearer = /^Bearer\s+(.+)$/i.exec(authorization);
  return bearer ? bearer[1].trim() : '';
}

/** 读请求体；空体返回空对象，坏 JSON 抛 400。 */
const MAX_JSON_BODY_BYTES = 1024 * 1024;

async function readJson(request) {
  const declaredLength = Number(request.headers.get('content-length'));
  if (Number.isFinite(declaredLength) && declaredLength > MAX_JSON_BODY_BYTES) {
    throw { code: 'BODY_TOO_LARGE', status: 413, message: 'JSON 请求体超过大小限制' };
  }
  if (!request.body) return {};
  const reader = request.body.getReader();
  const chunks = [];
  let size = 0;
  try {
    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      size += value.byteLength;
      if (size > MAX_JSON_BODY_BYTES) {
        await reader.cancel();
        throw { code: 'BODY_TOO_LARGE', status: 413, message: 'JSON 请求体超过大小限制' };
      }
      chunks.push(value);
    }
  } finally {
    reader.releaseLock();
  }
  const text = new TextDecoder().decode(Buffer.concat(chunks.map((chunk) => Buffer.from(chunk))));
  if (!text.trim()) return {};
  try { return JSON.parse(text); } catch { throw { code: 'BAD_JSON', status: 400, message: '请求内容不是合法的 JSON' }; }
}

/** 面板来源检查：只在带 origin 时比对，和原版一致（不带 origin 直接放行）。 */
function assertAgentOrigin(request) {
  const origin = String(request.headers.get('origin') || '');
  if (!origin) return;
  if (origin !== new URL(ADDIN_ORIGIN).origin) {
    throw { code: 'AGENT_ORIGIN_REFUSED', message: '该接口只允许 WPS Connector 面板访问。', details: { origin, expected: ADDIN_ORIGIN } };
  }
}

/** 把 DSH 路径 /api/connector/xxx 归一成原版路径 /api/xxx。 */
function normalizePath(path) {
  return path.startsWith(`${ROUTE_PREFIX}/`) ? `/api/${path.slice(ROUTE_PREFIX.length + 1)}` : path;
}

// ── 状态 ────────────────────────────────────────────────────────────────
const store = createStore();
let loaded = null;

/** 启动时把磁盘上的绑定和对话状态读进内存。只会跑一次。 */
export function ensureLoaded() {
  if (!loaded) loaded = loadBindings(store).catch((error) => {
    loaded = null;
    throw error;
  });
  return loaded;
}

export function getStore() { return store; }

/** 工具清单：直接复用原版的定义，加载项和 DSH 看到的是同一份。 */
let toolCache = null;
export async function loadTools() {
  if (toolCache) return toolCache;
  const candidates = [
    process.env.CONNECTOR_SUITE_TOOLS,
    // 随插件打包的那份，装插件后就能用，不依赖本机有没有装旧版
    new URL('./assets/shared/toolSchemas.js', import.meta.url).href,
  ].filter(Boolean);
  for (const spec of candidates) {
    try {
      const mod = await import(spec);
      if (Array.isArray(mod.tools)) { toolCache = mod.tools; return toolCache; }
    } catch { /* 试下一个 */ }
  }
  toolCache = [];
  return toolCache;
}

/**
 * 工具清单不可用时退化成"按名字放行"，不阻塞文档读写。
 * Office 侧的工具（office./excel./word. 前缀）单独一份清单：WPS 清单里没有它们，
 * 一起查才不会把 Office 加载项发来的工具调用误判成 404。
 */
const FALLBACK_TOOL_PATTERN = /^(wps|et|wpp)\.[a-z_]+$/;
const FALLBACK_OFFICE_PATTERN = /^(office|excel|word)\.[a-z_]+$/;
let officeToolCache = null;
async function loadOfficeTools() {
  if (officeToolCache) return officeToolCache;
  for (const spec of [
    process.env.CONNECTOR_SUITE_OFFICE_TOOLS,
    new URL('./assets/shared/officeToolSchemas.js', import.meta.url).href,
  ].filter(Boolean)) {
    try {
      const mod = await import(spec);
      if (Array.isArray(mod.tools)) { officeToolCache = mod.tools; return officeToolCache; }
    } catch { /* 试下一个 */ }
  }
  officeToolCache = [];
  return officeToolCache;
}
async function toolExists(name) {
  const [tools, officeTools] = await Promise.all([loadTools(), loadOfficeTools()]);
  if (tools.some((tool) => tool.name === name)) return true;
  if (officeTools.some((tool) => tool.name === name)) return true;
  // 两份清单都读不到时才退化放行，否则未知工具必须 404，不能靠名字猜。
  if (!tools.length && !officeTools.length) {
    return FALLBACK_TOOL_PATTERN.test(name) || FALLBACK_OFFICE_PATTERN.test(name);
  }
  return false;
}

function requireSession(sessionId) {
  pruneOfflineSessions(store);
  const session = store.sessions.get(sessionId);
  if (!session) throw { code: 'SESSION_NOT_FOUND', message: `Session not found: ${sessionId}` };
  return session;
}

// ── 面板视图：面板当前停在哪个页签，只存在内存里 ────────────────────────
const paneViews = new Map();

/** 把面板传来的页签名归一成四个合法值，其余一律回到"连接器"。 */
function normalizePaneView(view) {
  const requested = String(view || '').trim().toLowerCase();
  if (requested === 'agent') return 'agent';
  if (requested === 'sync' || requested === 'table-sync') return 'sync';
  if (['table-format', 'table-format-template', '格式模板', '表格格式'].includes(requested)) return 'table-format';
  return 'connector';
}

function getPaneView(sessionId) {
  requireSession(sessionId);
  return paneViews.get(sessionId) || { view: 'connector', updatedAt: '' };
}

function setPaneView(sessionId, view) {
  requireSession(sessionId);
  const state = { view: normalizePaneView(view), updatedAt: nowIso() };
  paneViews.set(sessionId, state);
  return state;
}

/**
 * 处理一个请求。
 * @param opts.admit  可选。源策略围栏（index.js sourceFence），已统一成
 *                    「数字状态码 = 拒绝，null/undefined = 放行」；宿主的凭据/owner
 *                    校验在路由分发前已完成，这里不重复验证凭据。
 * @param opts.origin 可选。当前 DSH 的访问地址，用于告诉加载项。
 */
export async function handleConnectorFetch(request, { admit, origin, dshContext } = {}) {
  const url = new URL(request.url || '/', 'http://127.0.0.1');
  const rawPath = url.pathname;
  const path = normalizePath(rawPath);
  const method = (request.method || 'GET').toUpperCase();

  // 浏览器跨站请求一律拒绝（放在最前面，不给任何接口开口子）。
  // 无 Origin 的原生客户端/旧测试兼容；一旦浏览器提供 Origin，握手只信任本机加载项。
  const requestOrigin = request.headers.get('origin');
  if (request.headers.get('sec-fetch-site') === 'cross-site'
      || (path === '/api/handshake' && method === 'GET' && requestOrigin && !TRUSTED_HANDSHAKE_ORIGINS.has(requestOrigin))) {
    return json(403, { ok: false, error: { code: 'FORBIDDEN', message: '不接受跨站请求', details: {} } });
  }
  if (method === 'OPTIONS') return new Response(null, { status: 204, headers: CORS_HEADERS });

  // 加载项页面和图标走静态服务：manifest/ribbon 里写的是别名路径，不走接口那套标识检查。
  // 放在握手之前，是因为加载项要先拿到页面才能去握手。
  if (isStaticPath(rawPath)) {
    try {
      return await handleAddinStatic(request);
    } catch (error) {
      return sendError(error);
    }
  }

  // 健康检查和握手：不需要标识，任何本机程序都能用
  if (path === '/api/health' && method === 'GET') {
    return json(200, { ok: true, name: 'connector-suite-dsh', time: nowIso(), origin: origin ?? null });
  }
  // 轮询测量：只有计数和唤醒延迟，不含任何会话或文档内容。
  if (path === '/api/metrics/commands' && method === 'GET') {
    return json(200, { ok: true, metrics: pollMetricsSnapshot(store) });
  }
  if (path === '/api/handshake' && method === 'GET') {
    return json(200, { token: processToken, origin: origin ?? null });
  }

  // 产品版本查询：Office 加载项的"检查更新"面板启动时就会调一次。
  // 原来走本机另装的 Connector Platform（40315），现在由插件自己回答，
  // 这样插件不依赖任何独立后台。加载项发这条请求时不带访问标识，所以放在标识检查之前。
  // 这两个接口只读信息、不改任何东西，不带标识是安全的。
  if (path === '/api/update/check' && method === 'GET') {
    return json(200, {
      ok: true,
      current: { version: PRODUCT_VERSION, build: '' },
      latest: null,
      updateAvailable: false,
      versionState: 'unknown',
      channel: 'dsh-plugin',
      checkedAt: nowIso(),
      source: { kind: 'dsh-plugin', url: '', remoteConfigured: false },
      warning: null,
    });
  }
  // 统一更新：插件没有自己的更新通道，升级方式是在 DSH 里更新插件。
  // 明确告诉调用方怎么做，而不是假装已开始安装。
  if (path === '/api/update/apply' && method === 'POST') {
    return json(200, {
      ok: false,
      error: {
        code: 'UPDATE_NOT_SUPPORTED',
        message: '插件形态没有独立更新通道，请到 DeepSeek Harness 的插件页更新本插件。',
        details: {},
      },
    });
  }

  // 源策略围栏（无副作用；跨站/异源拒绝；凭据校验已由宿主完成）
  if (admit) {
    const rejection = admit({
      method,
      url: rawPath + url.search,
      headers: Object.fromEntries(request.headers),
      signal: request.signal,
    });
    if (rejection !== undefined && rejection !== null) {
      return json(rejection, { ok: false, error: { code: hostRejectionCode(rejection), message: `rejected by host (${rejection})`, details: {} } });
    }
  }
  if (!tokenMatches(requestToken(request))) return unauthorized();

  // 演示用的两条接口保留，方便以后排查连通性
  if (path === '/api/ping' && method === 'GET') {
    return json(200, { ok: true, pong: true, via: origin ? 'dsh' : 'fixed-port' });
  }
  if (path === '/api/echo' && method === 'POST') {
    try { return json(200, { ok: true, echo: await readJson(request) }); }
    catch (error) { return sendError(error); }
  }

  try {
    await ensureLoaded();
    return await dispatch(request, url, path, method, dshContext);
  } catch (error) {
    return sendError(error);
  }
}

/** 真正的路由分发表。 */
async function dispatch(request, url, path, method, dshContext) {
  // ── 通用转发：DSH 端口上没法登记带会话号/命令号的路径，用这一条代转 ──
  // 用法：POST /api/connector/call  {"method":"POST","path":"/api/sessions/S1/heartbeat","body":{}}
  if (path === '/api/call' && method === 'POST') {
    const input = await readJson(request);
    const targetMethod = String(input.method || 'GET').toUpperCase();
    const targetPath = normalizePath(String(input.path || ''));
    if (!targetPath.startsWith('/api/') || targetPath === '/api/call') {
      throw { code: 'INVALID_ARGUMENT', status: 400, message: 'call 只能转发 /api 下的其他接口', details: { path: targetPath } };
    }
    if (!['GET', 'POST', 'DELETE'].includes(targetMethod)) {
      throw { code: 'INVALID_ARGUMENT', status: 400, message: '不支持的请求方法', details: { method: targetMethod } };
    }
    const forwardUrl = new URL(targetPath, 'http://127.0.0.1');
    if (input.query && typeof input.query === 'object') {
      for (const [key, value] of Object.entries(input.query)) {
        if (value !== undefined && value !== null) forwardUrl.searchParams.set(key, String(value));
      }
    }
    const forwardHeaders = new Headers();
    for (const name of ['origin', 'sec-fetch-site', 'content-type']) {
      const value = request.headers.get(name);
      if (value) forwardHeaders.set(name, value);
    }
    forwardHeaders.set('x-connector-token', processToken);
    const forwardBody = targetMethod === 'GET' || input.body === undefined ? undefined : JSON.stringify(input.body);
    const forwardRequest = new Request(forwardUrl, { method: targetMethod, headers: forwardHeaders, body: forwardBody });
    return dispatch(forwardRequest, forwardUrl, targetPath, targetMethod, dshContext);
  }

  // ── 辅助接口 ──
  if (path === '/api/tools/schema' && method === 'GET') {
    return json(200, { ok: true, tools: await loadTools() });
  }
  if (path === '/api/debug/commands' && method === 'GET') {
    return json(200, { ok: true, ...commandDebugSummary(store) });
  }
  if (path === '/api/clipboard' && method === 'GET') {
    assertAgentOrigin(request);
    return json(200, { ok: true, text: await readSystemClipboard() });
  }
  if (path === '/api/clipboard' && method === 'POST') {
    assertAgentOrigin(request);
    const input = await readJson(request);
    await writeSystemClipboard(input.text);
    return json(200, { ok: true });
  }

  // ── 会话列表与注册 ──
  if (path === '/api/sessions' && method === 'GET') {
    const input = Object.fromEntries(url.searchParams.entries());
    const sessions = listSessions(store, input);
    return json(200, {
      ok: true, sessions, count: sessions.length,
      filters: {
        onlyOnline: queryBool(input.onlyOnline, false),
        includeOffline: queryBool(input.includeOffline, false),
        host: input.host ? normalizeHost(input.host) : '',
        onlyBound: queryBool(input.onlyBound, false),
      },
    });
  }
  if (path === '/api/sessions/register' && method === 'POST') {
    const body = await readJson(request);
    const session = registerSession(store, body);
    session.binding = findBindingForSession(store, session) || null;
    // token 跟着注册结果一起给：taskpane 注册完才拿得到会话号，只回 session 的话它没有标识可带。
    return json(200, { ok: true, token: processToken, session: publicSession(store, session) });
  }
  // 加载项上报"我还开着哪些文档"。之前只有活跃文档会被注册、关掉的文档也不会注销，
  // 所以面板列出的文件和 WPS 里实际开着的不一致。这条接口按上报的清单对齐。
  if (path === '/api/sessions/reconcile' && method === 'POST') {
    const body = await readJson(request);
    const result = reconcileSessions(store, body);
    if (Array.isArray(result.carriedBindings) && result.carriedBindings.length) {
      // 另存为改名后把旧文档键上的绑定迁到新文档键，落盘后才能跨重启保留。
      await persistBindings(store);
      await persistAgentProviderState(store);
    }
    for (const session of result.sessions) paneViews.delete(session.sessionId);
    return json(200, { ok: true, ...result, count: result.sessions.length });
  }

  // HTTP bodies, including forwarded /api/call bodies, cannot authenticate a DSH conversation.
  if ((/^\/api\/sessions\/[^/]+\/binding$/.test(path) && method !== 'GET')
    || (/^\/api\/agent\/[^/]+\/(?:provider-binding|rebind)$/.test(path) && method !== 'GET')
    || (/^\/api\/sessions\/[^/]+\/(?:active-context\/refresh|operation-scope)$/.test(path) && method === 'POST')
    || (/^\/api\/tools\//.test(path) && method === 'POST')
    || (/^\/api\/deepseek\/(?:sessions|tool)$/.test(path) && method === 'POST')) {
    throw { code: 'TRUSTED_IDENTITY_REQUIRED', status: 403, message: 'HTTP 请求无法认证当前 DSH 对话，请使用对话工具。' };
  }

  // ── 会话级接口（带会话号）──
  const binding = /^\/api\/sessions\/([^/]+)\/binding$/.exec(path);
  if (binding) {
    const session = requireSession(binding[1]);
    if (method === 'GET') {
      session.binding = findBindingForSession(store, session) || null;
      session.lastSeenAt = nowIso();
      return json(200, { ok: true, session: publicSession(store, session), binding: session.binding });
    }
    if (method === 'POST') {
      const body = await readJson(request);
      if (body.documentIdentity || body.documentName || body.documentPath || body.host) {
        session.documentIdentity = body.documentIdentity || session.documentIdentity;
        session.documentName = body.documentName || session.documentName;
        session.host = normalizeHost(body.host || session.host);
        session.documentKey = documentKeyFor(session);
      }
      // upsertBinding 在解除绑定时返回的是"是否删掉了"的布尔值，不是绑定本身。
      // 统一从会话上取，取不到就是 null。
      const saved = await upsertBinding(store, session, body.binding || body);
      await persistBindings(store);
      return json(200, { ok: true, session: publicSession(store, session), binding: session.binding || null, cleared: saved === false || saved === true ? saved : false });
    }
    if (method === 'DELETE') {
      // 原版 WPS bridge 没有这条；Office 版有。补上，让面板的"解除绑定"能工作。
      const cleared = await removeBinding(store, session);
      return json(200, { ok: true, session: publicSession(store, session), binding: null, cleared });
    }
  }

  const paneView = /^\/api\/sessions\/([^/]+)\/pane-view$/.exec(path);
  if (paneView && method === 'GET') {
    return json(200, { ok: true, sessionId: paneView[1], ...getPaneView(paneView[1]) });
  }
  if (paneView && method === 'POST') {
    const body = await readJson(request);
    return json(200, { ok: true, sessionId: paneView[1], ...setPaneView(paneView[1], body.view) });
  }

  const scope = /^\/api\/sessions\/([^/]+)\/operation-scope$/.exec(path);
  if (scope && method === 'POST') {
    const session = requireSession(scope[1]);
    const body = await readJson(request);
    const mode = body.mode === 'selection' ? 'selection' : 'document';
    session.operationScope = mode === 'selection'
      ? { mode, confirmedAt: nowIso(), context: body.context || session.activeContext || {} }
      : { mode: 'document', confirmedAt: nowIso() };
    session.lastSeenAt = nowIso();
    return json(200, { ok: true, session: publicSession(store, session), operationScope: session.operationScope });
  }

  const refresh = /^\/api\/sessions\/([^/]+)\/active-context\/refresh$/.exec(path);
  if (refresh && method === 'POST') {
    const session = requireSession(refresh[1]);
    if (session.status !== 'online') throw { code: 'SESSION_OFFLINE', message: 'Session is offline.', details: { sessionId: session.sessionId } };
    const host = String(session.host || '');
    const tool = host.startsWith('et') ? 'et.read_selection' : host.startsWith('wpp') ? 'wpp.read_selection' : '';
    if (!tool) throw { code: 'HOST_UNSUPPORTED', message: 'Active context refresh is only supported for WPS ET/WPP sessions.', details: { host: session.host } };
    const body = await readJson(request).catch(() => ({}));
    const force = body.force === true;
    const lastMs = Number(session.lastActiveContextRefreshMs || 0);
    const elapsed = Date.now() - lastMs;
    const minInterval = 5000;
    if (!force && session.activeContext && elapsed >= 0 && elapsed < minInterval) {
      session.lastSeenAt = nowIso();
      return json(200, { ok: true, session: publicSession(store, session), activeContext: session.activeContext, cached: true, nextRefreshAfterMs: minInterval - elapsed });
    }
    try {
      const result = await dispatchToSession(store, tool, { sessionId: session.sessionId }, { requireBinding: false });
      session.activeContext = result.result || session.activeContext;
      session.lastActiveContextRefreshMs = Date.now();
      session.lastSeenAt = nowIso();
      return json(200, { ok: true, session: publicSession(store, session), activeContext: session.activeContext, commandId: result.commandId, cached: false });
    } catch (error) {
      throw { code: error?.code || 'ACTIVE_CONTEXT_REFRESH_FAILED', message: error?.message || String(error), details: error?.details || {} };
    }
  }

  const heartbeat = /^\/api\/sessions\/([^/]+)\/heartbeat$/.exec(path);
  if (heartbeat && method === 'POST') {
    const session = requireSession(heartbeat[1]);
    const body = await readJson(request);
    heartbeatSession(store, session, body);
    session.binding = findBindingForSession(store, session) || session.binding || null;
    return json(200, { ok: true, session: publicSession(store, session) });
  }

  const nextCommand = /^\/api\/sessions\/([^/]+)\/commands\/next$/.exec(path);
  if (nextCommand && method === 'GET') {
    const session = requireSession(nextCommand[1]);
    const waitMs = Math.min(Math.max(Number(url.searchParams.get('waitMs') || 0), 0), 25000);
    const signal = request.signal || null;
    recordPollMetric(store, 'nextRequests');
    let taken = takeNextCommand(store, session);
    if (taken.busy) recordPollMetric(store, 'busy');
    else if (taken.command) recordPollMetric(store, 'immediateCommand');
    if (!taken.command && !taken.busy && waitMs > 0) {
      taken = await waitForNextCommand(store, session, waitMs, { signal });
    }
    // 客户端已断开：等待者立刻撤销，不派发任何命令。
    if (taken.aborted) return json(200, { ok: true, command: null, aborted: true });
    if (taken.busy) return json(200, { ok: true, command: null, busy: true });
    if (!taken.command) return json(200, { ok: true, command: null, ...(taken.waitTimedOut ? { waited: true } : {}) });
    // 命令已标记派发但响应一个字节都没写：客户端此刻已断开就必须放回队列，
    // 否则它会悬到超时变 unknown 并一直占着写锁。
    if (signal?.aborted && requeueDispatchedCommand(store, session, taken.command.commandId)) {
      return json(200, { ok: true, command: null, aborted: true });
    }
    return json(200, { ok: true, command: taken.command });
  }

  const commandHeartbeat = /^\/api\/commands\/([^/]+)\/heartbeat$/.exec(path);
  if (commandHeartbeat && method === 'POST') {
    const command = store.commands.get(commandHeartbeat[1]);
    if (!command) throw { code: 'COMMAND_NOT_FOUND', message: `Command not found: ${commandHeartbeat[1]}` };
    const body = await readJson(request);
    if (body.activeCommandId !== command.commandId) throw { code: 'COMMAND_ID_MISMATCH', message: 'Heartbeat command identity mismatch.' };
    const outcome = heartbeatCommand(store, command, body);
    return json(200, { ok: true, commandId: command.commandId, ...outcome });
  }

  const commandResult = /^\/api\/commands\/([^/]+)\/result$/.exec(path);
  if (commandResult && method === 'POST') {
    const command = store.commands.get(commandResult[1]);
    if (!command) throw { code: 'COMMAND_NOT_FOUND', message: `Command not found: ${commandResult[1]}` };
    const body = await readJson(request);
    // 回执只认"同一份"：重送同一份直接返回已记账结论，不会让宿主把写操作再执行一遍。
    const outcome = submitReceipt(store, command, body);
    return json(200, {
      ok: true,
      commandId: command.commandId,
      status: outcome.status,
      duplicate: outcome.duplicate,
      late: outcome.late,
    });
  }

  // 迟到回执显式对账：unknown 命令的写锁只能从这里放。
  const commandReconcile = /^\/api\/commands\/([^/]+)\/reconcile$/.exec(path);
  if (commandReconcile && method === 'POST') {
    const command = store.commands.get(commandReconcile[1]);
    if (!command) throw { code: 'COMMAND_NOT_FOUND', message: `Command not found: ${commandReconcile[1]}` };
    const body = await readJson(request);
    const outcome = reconcileLateReceipt(store, command, body);
    return json(200, { ok: true, commandId: command.commandId, ...outcome });
  }

  // ── 会话上下文与注销 ──
  const sessionContext = /^\/api\/sessions\/([^/]+)\/context$/.exec(path);
  if (sessionContext && method === 'GET') {
    const session = requireSession(sessionContext[1]);
    return json(200, {
      ok: true,
      sessionId: session.sessionId,
      host: session.host,
      documentName: session.documentName,
      documentKey: session.documentKey,
      documentIdentity: session.documentIdentity || null,
      activeContext: session.activeContext || null,
      operationScope: session.operationScope || { mode: 'document' },
      binding: findBindingForSession(store, session) || null,
    });
  }

  const currentThread = /^\/api\/sessions\/([^/]+)\/binding\/current-thread$/.exec(path);
  if (currentThread && method === 'GET') {
    // 面板刷新后要问"这个文档现在绑在哪个对话上"，不能只看会话内存里的旧值。
    const session = requireSession(currentThread[1]);
    const binding = findBindingForSession(store, session) || null;
    session.binding = binding;
    return json(200, { ok: true, sessionId: session.sessionId, binding, threadId: binding?.threadId || '', threadTitle: binding?.threadTitle || '' });
  }

  const sessionOnly = /^\/api\/sessions\/([^/]+)$/.exec(path);
  if (sessionOnly && method === 'DELETE') {
    // 加载项关闭文档时主动注销。绑定留在磁盘上：它是文档级的，重新打开还要用。
    const session = requireSession(sessionOnly[1]);
    store.sessions.delete(session.sessionId);
    paneViews.delete(session.sessionId);
    return json(200, { ok: true, sessionId: session.sessionId, removed: true });
  }

  // ── 对话提供方：只做绑定，聊天能力一律 501 ──
  // 这里不假装能聊天：插件没有对话运行时，编一个"发送成功"会让面板以为消息真的发出去了。
  const notImplemented = (what) => ({
    code: 'NOT_IMPLEMENTED',
    status: 501,
    message: `${what}尚未实现：本插件只负责文档读写和绑定，不提供对话运行时，请回到 DSH 对话里操作。`,
    details: {},
  });

  if (path === '/api/agent/providers' && method === 'GET') {
    return json(200, {
      ok: true,
      providers: [
        { id: 'codex', label: 'Codex', available: true, description: '绑定到本机 Codex 对话' },
        { id: 'deepseek', label: 'DeepSeek', available: true, description: '只能保存绑定，聊天接口未实现' },
      ],
    });
  }

  if (path === '/api/agent/catalog' && method === 'GET') {
    const provider = normalizeAgentProvider(url.searchParams.get('provider'));
    // Two independent catalogs; never substitute Codex data for DSH.
    if (provider === 'deepseek') {
      const catalog = await readDeepseekCatalog(dshContext, request.signal);
      return json(200, { ok: true, provider, ...catalog });
    }
    const catalog = await readCodexCatalog({ force: queryBool(url.searchParams.get('refresh'), false) });
    return json(200, { ok: true, provider, ...catalog });
  }

  const agentHistory = /^\/api\/agent\/([^/]+)\/history$/.exec(path);
  if (agentHistory && method === 'GET') throw notImplemented('对话历史读取');
  const agentMessage = /^\/api\/agent\/([^/]+)\/message$/.exec(path);
  if (agentMessage && method === 'POST') throw notImplemented('发送对话消息');
  const agentInterrupt = /^\/api\/agent\/([^/]+)\/interrupt$/.exec(path);
  if (agentInterrupt && method === 'POST') throw notImplemented('中断对话');

  const providerBinding = /^\/api\/agent\/([^/]+)\/provider-binding$/.exec(path);
  if (providerBinding) {
    const session = requireSession(providerBinding[1]);
    if (method === 'GET') {
      const provider = normalizeAgentProvider(url.searchParams.get('provider'));
      return json(200, { ok: true, sessionId: session.sessionId, provider, binding: savedAgentThread(store, session, provider) });
    }
    if (method === 'POST') {
      const body = await readJson(request);
      const provider = normalizeAgentProvider(body.provider);
      const input = body.binding && typeof body.binding === 'object' ? body.binding : {};
      // 传空对象等于解除这个提供方下的绑定：面板的"清除绑定"就是这么发的。
      const saved = Object.keys(input).length ? saveAgentThread(store, session, provider, input) : null;
      if (!saved) deleteAgentThread(store, session, provider);
      await persistAgentProviderState(store);
      return json(200, { ok: true, sessionId: session.sessionId, provider, binding: saved });
    }
  }

  const agentRebind = /^\/api\/agent\/([^/]+)\/rebind$/.exec(path);
  if (agentRebind && method === 'POST') {
    // 重新绑定 = 丢掉这个文档记住的对话，下次保存绑定时从头选。
    const session = requireSession(agentRebind[1]);
    const body = await readJson(request).catch(() => ({}));
    const provider = normalizeAgentProvider(body.provider);
    const had = Boolean(savedAgentThread(store, session, provider));
    deleteAgentThread(store, session, provider);
    await persistAgentProviderState(store);
    return json(200, { ok: true, sessionId: session.sessionId, provider, rebind: true, cleared: had, binding: null });
  }

  const agentStatus = /^\/api\/agent\/([^/]+)\/status$/.exec(path);
  if (agentStatus && method === 'GET') {
    // 面板靠 run/sync 判断"是否正在生成"。没有对话运行时就永远为空，让面板老实显示空闲。
    requireSession(agentStatus[1]);
    return json(200, { ok: true, sessionId: agentStatus[1], run: null, sync: null });
  }

  // ── 原版 bridge 的目录接口：面板选中 Codex 时打的就是这两个路径 ──
  // 不补的话面板会拿到 404，退回到"无项目/无对话"的空态。
  if (path === '/api/catalog' && method === 'GET') {
    const catalog = await readCodexCatalog({ force: queryBool(url.searchParams.get('refresh'), false) });
    return json(200, { ok: true, ...catalog });
  }
  if (path === '/api/catalog/refresh' && method === 'POST') {
    invalidateCodexCatalog();
    const catalog = await readCodexCatalog({ force: true });
    return json(200, { ok: true, ...catalog });
  }

  // ── 项目与对话目录：直接读本机 Codex 的存储，和面板的 /api/agent/catalog 同源 ──
  if (path === '/api/projects' && method === 'GET') {
    const catalog = await readCodexCatalog();
    return json(200, { ok: true, projects: catalog.projects, diagnostics: catalog.diagnostics });
  }
  if (path === '/api/projects/reload' && method === 'POST') {
    invalidateCodexCatalog();
    const catalog = await readCodexCatalog({ force: true });
    return json(200, { ok: true, projects: catalog.projects, diagnostics: catalog.diagnostics });
  }
  if (path === '/api/threads' && method === 'GET') {
    const catalog = await readCodexCatalog();
    return json(200, { ok: true, threads: catalog.threads, diagnostics: catalog.diagnostics });
  }
  if (path === '/api/threads/reload' && method === 'POST') {
    invalidateCodexCatalog();
    const catalog = await readCodexCatalog({ force: true });
    return json(200, { ok: true, threads: catalog.threads, diagnostics: catalog.diagnostics });
  }

  // ── 长耗时操作进度：插件侧没有操作表，不假装有进度 ──
  const operationGet = /^\/api\/operations\/([^/]+)$/.exec(path);
  if (operationGet && method === 'GET') throw notImplemented('操作进度查询');
  const operationCancel = /^\/api\/operations\/([^/]+)\/cancel$/.exec(path);
  if (operationCancel && method === 'POST') throw notImplemented('操作取消');

  // ── 工具调用 ──
  // /api/tools/{族}/{名} 覆盖 wps/et/wpp 和 office/excel/word：工具名必须在清单里找得到。
  const toolCall = /^\/api\/tools\/([^/]+)\/([^/]+)$/.exec(path);
  if (toolCall && method === 'POST') {
    const toolName = `${toolCall[1]}.${toolCall[2]}`;
    if (!(await toolExists(toolName))) throw { code: 'TOOL_NOT_FOUND', message: `Unknown tool: ${toolName}` };
    const input = await readJson(request);
    const result = await dispatchToSession(store, toolName, input);
    return json(200, { ok: true, ...result });
  }

  // ── DSH 对话入口 ──
  if (path === '/api/deepseek/sessions' && method === 'POST') {
    const body = await readJson(request);
    const sessions = deepseekSessions(store, String(body.threadId || ''));
    return json(200, { ok: true, sessions, count: sessions.length });
  }
  if (path === '/api/deepseek/tool' && method === 'POST') {
    const result = await deepseekTool(store, await readJson(request));
    return json(200, { ok: true, ...result });
  }

  return notFound(method, path);
}

/** 供插件内部直接调用工具（不经过 HTTP），跳过来源和标识检查。 */
export async function runTool(toolName, input = {}, { identity } = {}) {
  await ensureLoaded();
  if (!(await toolExists(toolName))) throw { code: 'TOOL_NOT_FOUND', message: `Unknown tool: ${toolName}` };
  return dispatchToAgentSession(store, toolName, input, identity);
}

/**
 * 两条监听共用的请求处理：把 node 的 req/res 包成 WHATWG Request 交给同一套逻辑，
 * 再把 Response 写回去。http 和 https 只有"怎么建 server"不同，路由、静态、标识检查完全一样。
 */
function createRequestListener(host, port, paneHandler = null, dshContext = null) {
  return async (req, res) => {
    try {
      if (!isLoopbackHostHeader(req.headers.host, port)) {
        res.writeHead(403, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' });
        res.end(JSON.stringify({ ok: false, error: { code: 'FORBIDDEN', message: '仅接受本机 Host', details: {} } }));
        return;
      }
      // IPv6 字面量必须加方括号才能拼出合法 URL，否则 ::1 会把 new URL 抛掉。
      const urlHost = String(host).includes(':') ? `[${host}]` : host;
      const url = new URL(req.url || '/', `http://${urlHost}:${port}`);
      const headers = new Headers();
      for (const [key, value] of Object.entries(req.headers)) {
        if (value === undefined) continue;
        if (Array.isArray(value)) for (const v of value) headers.append(key, v);
        else headers.set(key, value);
      }
      const hasBody = req.method !== 'GET' && req.method !== 'HEAD';
      // 响应没写完就断开 = 客户端走了。把它变成 signal，长轮询等待者才能立刻撤销。
      const controller = new AbortController();
      res.on('close', () => {
        if (res.writableFinished) return;
        try { controller.abort(); } catch { /* 忽略 */ }
      });
      const request = new Request(url, {
        method: req.method, headers, body: hasBody ? req : undefined, duplex: 'half', signal: controller.signal,
      });
      // 面板接口和加载项接口走两套逻辑：面板不要访问标识，加载项要。
      // 面板路径在 DSH 端口上叫 /api/connector/pane/…，固定端口上沿用同一个名字，
      // 这样面板换端口时只要换前缀，不用改路径。
      const isPane = paneHandler && url.pathname.startsWith(`${ROUTE_PREFIX}/pane/`);
      const response = isPane
        ? await paneHandler(request)
        : await handleConnectorFetch(request, { origin: null, dshContext });
      if (res.destroyed) return;
      res.writeHead(response.status, Object.fromEntries(response.headers));
      res.end(Buffer.from(await response.arrayBuffer()));
    } catch (error) {
      if (res.destroyed) return;
      if (!res.headersSent) res.writeHead(500, { 'content-type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ ok: false, error: { code: 'INTERNAL_ERROR', message: String(error?.message || error), details: {} } }));
    }
  };
}

/**
 * 在固定端口上开监听，把请求交给同一套处理逻辑。
 * 加载项永远访问这个固定端口，不需要知道 DSH 这次用的是哪个端口。
 * @param paneHandler 可选。面板接口的处理函数，传了才响应 /api/connector/pane/…
 * @returns 关闭函数
 */
export async function listenFixedPort(port, host = '127.0.0.1', paneHandler = null, dshContext = null) {
  const server = createServer(createRequestListener(host, port, paneHandler, dshContext));
  await new Promise((resolve, reject) => { server.once('error', reject); server.listen(port, host, resolve); });
  return () => new Promise((resolve) => { server.close(() => resolve()); server.closeAllConnections?.(); });
}

/**
 * Office 加载项只认 https（manifest 里写死 https://localhost:40261），
 * 所以除了 http 还要开一条 tls 监听，证书用一键配置时生成的那对。
 * 证书读不到就抛出去，由调用方决定降级——Office 侧不能用了但 WPS 侧照常。
 *
 * 证书物料两种来源，二选一：
 *   - Windows：pfx + passphrase（只给 PFX，不导 PEM——PowerShell 5.1 的 RSA 类
 *     没有 ExportPkcs8PrivateKey/ExportPkcs1PrivateKey，从 PFX 导 PKCS#8 PEM 走不通）。
 *   - macOS：certPath + keyPath（一对 PEM），原样保留。
 *
 * 另外，manifest 写死的是 localhost，Windows 上 localhost 可能先解析到 ::1，
 * 所以主监听（127.0.0.1）成功后再用同一套 TLS 选项和同一个 request handler
 * 起一个只绑 ::1 的 server。主监听成功就算成功，::1 起不来只记原因。
 *
 * @returns 关闭函数（关掉主监听和所有回环监听）。关闭函数上挂 server / loopbackServers / loopbackNote，
 *          现有调用方只把它当 close 用，行为不变。
 */
export async function listenFixedPortHttps(port, {
  host = '127.0.0.1', certPath, keyPath, pfx, passphrase, paneHandler = null, dshContext = null,
} = {}) {
  const tls = pfx
    ? { pfx, ...(passphrase ? { passphrase } : {}) }
    : { cert: readFileSync(certPath), key: readFileSync(keyPath) };
  const server = createHttpsServer(tls, createRequestListener(host, port, paneHandler, dshContext));
  await new Promise((resolve, reject) => { server.once('error', reject); server.listen(port, host, resolve); });

  // 主监听已就绪；::1 只是为了让 localhost 两种解析结果都能连上，起不来不算失败。
  const loopbackServers = [];
  let loopbackNote = '';
  try {
    const ipv6 = createHttpsServer(tls, createRequestListener('::1', port, paneHandler, dshContext));
    await new Promise((resolve, reject) => { ipv6.once('error', reject); ipv6.listen(port, '::1', resolve); });
    loopbackServers.push(ipv6);
  } catch (error) {
    // 只记错误码和系统消息，不带证书路径、口令等任何物料信息。
    loopbackNote = `::1 监听未启用（${error?.code || ''} ${error?.message || String(error)}）`.trim();
  }
  // 两处都挂：主 server 上和返回的关闭函数上，调用方按原样当 close 用不受影响，需要时两处都读得到。
  server.loopbackServers = loopbackServers;
  server.loopbackNote = loopbackNote;

  const close = () => Promise.all([
    new Promise((resolve) => { server.close(() => resolve()); server.closeAllConnections?.(); }),
    ...loopbackServers.map((extra) => new Promise((resolve) => { extra.close(() => resolve()); extra.closeAllConnections?.(); })),
  ]).then(() => {});
  // 挂在返回的关闭函数上：调用方按原样当 close 用，不破坏；需要时能读到主 server 和 ::1 的情况。
  close.server = server;
  close.loopbackServers = loopbackServers;
  close.loopbackNote = loopbackNote;
  return close;
}

// 导出给离线测试用
export { store as _store, selectSession, savedAgentThread };
