// 文档绑定：记录"哪个文档属于哪个项目 / 哪个对话"。
// 默认使用插件独立目录，避免与旧 bridge 并行写入时覆盖其绑定。
import { readFile, writeFile, mkdir } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { homedir } from 'node:os';
import { randomUUID } from 'node:crypto';
import { canonicalDocumentKey, documentKeyFor, normalizeHost, normalizeText } from './sessionStore.js';

// 默认目录：macOS / Linux 沿用 ~/.local/share；Windows 用 %LOCALAPPDATA%，
// 环境变量缺失时回退到 <homedir>/AppData/Local。WPS_CONNECTOR_RUNTIME_ROOT 优先级最高。
function defaultRuntimeRoot() {
  if (process.platform === 'win32') {
    const localAppData = process.env.LOCALAPPDATA;
    if (localAppData) return join(localAppData, 'connector-suite-dsh', 'runtime');
    return join(homedir(), 'AppData', 'Local', 'connector-suite-dsh', 'runtime');
  }
  return join(homedir(), '.local/share/connector-suite-dsh/runtime');
}

const runtimeRoot = process.env.WPS_CONNECTOR_RUNTIME_ROOT || defaultRuntimeRoot();
export const bindingsPath = process.env.WPS_CONNECTOR_BINDINGS_PATH || join(runtimeRoot, 'project-bindings.local.json');
const agentProviderStatePath = process.env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH || join(runtimeRoot, 'agent-provider-state.local.json');

// 绑定里允许出现的字段。存文件时只留这些，避免把杂项写进去。
const bindingKeys = ['projectName', 'projectPath', 'projectId', 'threadId', 'threadTitle', 'threadCwd', 'conversationId', 'documentRole', 'bindingId', 'documentKey', 'host', 'documentName', 'createdAt', 'updatedAt'];
// 调用工具时用来定位绑定的字段。
const selectorBindingKeys = ['projectName', 'projectPath', 'projectId', 'threadId', 'conversationId', 'documentRole', 'bindingId', 'documentKey', 'host', 'documentName'];

/** 项目级回退（请求带项目路径/编号且与绑定一致时放行）默认开启，可用环境变量关掉。 */
export function projectFallbackEnabled() {
  return !/^(0|false|no|off)$/i.test(String(process.env.WPS_CONNECTOR_ALLOW_PROJECT_FALLBACK ?? '1').trim());
}

export function normalizeBinding(binding) {
  if (!binding || typeof binding !== 'object') return null;
  const out = {};
  for (const key of bindingKeys) {
    if (Object.prototype.hasOwnProperty.call(binding, key)) out[key] = String(binding[key] ?? '');
  }
  if (binding.documentIdentity && typeof binding.documentIdentity === 'object') out.documentIdentity = binding.documentIdentity;
  return Object.keys(out).length ? out : null;
}

export function hasProjectBinding(binding) {
  return Boolean(binding?.projectId || binding?.projectPath || binding?.projectName);
}

export function hasBindingSelector(binding) {
  return Boolean(binding?.bindingId || binding?.projectId || binding?.projectPath || binding?.projectName || binding?.threadId || binding?.conversationId);
}

/** 从工具参数里读出"想找哪个绑定"。支持直接传字段，也支持嵌在 binding 对象里。 */
export function requestedBinding(input = {}) {
  const nested = normalizeBinding(input.binding) || {};
  const direct = {};
  for (const key of selectorBindingKeys) {
    if (Object.prototype.hasOwnProperty.call(input, key)) direct[key] = String(input[key] ?? '');
  }
  const requested = { ...nested, ...direct };
  for (const key of Object.keys(requested)) {
    if (requested[key] === '' || key === 'createdAt' || key === 'updatedAt') delete requested[key];
  }
  return Object.keys(requested).length ? requested : null;
}

function threadOnlyBindingRequested(requested) {
  return Boolean(requested)
    && Object.keys(requested).length > 0
    && Object.keys(requested).every((key) => key === 'threadId' || key === 'conversationId');
}

function bindingProjectFallbackMatches(session, requested) {
  return Boolean(
    (requested.projectPath && String(requested.projectPath) === String(session.binding?.projectPath || ''))
    || (requested.projectId && String(requested.projectId) === String(session.binding?.projectId || '')),
  );
}

/**
 * 允许跨对话访问的两种情况：
 * ① 请求带项目路径/编号且与绑定一致；② 明确指定了会话号、且只按对话号筛选。
 */
export function crossThreadSessionAccessAllowed(session, requested, explicitSessionId) {
  if (!projectFallbackEnabled()) return false;
  if (bindingProjectFallbackMatches(session, requested)) return true;
  const actualThreadId = String(session?.binding?.threadId || session?.binding?.conversationId || '');
  return Boolean(explicitSessionId && actualThreadId && threadOnlyBindingRequested(requested));
}

/** 请求的绑定是否对得上这个会话。 */
export function bindingMatches(store, session, requested) {
  if (!requested) return true;
  const deepseek = savedAgentThread(store, session, 'deepseek');
  if (deepseek?.threadId && requested.threadId === deepseek.threadId
    && Object.keys(requested).every((key) => key === 'threadId')) {
    return true;
  }
  if (!session?.binding) return false;
  if (!hasBindingSelector(requested)) return false;
  const actualThreadId = String(session.binding.threadId || session.binding.conversationId || '');
  const requestedThreadId = String(requested.threadId || requested.conversationId || '');
  if (!hasProjectBinding(session.binding)) {
    return Boolean(
      (requested.bindingId && String(requested.bindingId) === String(session.binding.bindingId || ''))
      || (actualThreadId && requestedThreadId && actualThreadId === requestedThreadId),
    );
  }
  const projectFallback = projectFallbackEnabled() && bindingProjectFallbackMatches(session, requested);
  return Object.entries(requested).every(([key, value]) => {
    const actual = String(session.binding?.[key] ?? '');
    if (key === 'threadId' || key === 'conversationId') {
      if (value) {
        return !actual || actual === String(value)
          || String(value) === String(session.binding?.agentProvider || '') || projectFallback;
      }
      return !actual;
    }
    return actual === String(value);
  });
}

/** 找出这个会话对应的绑定。只按文档键匹配（与旧 bridge 一致），宿主不参与。 */
export function findBindingForSession(store, session) {
  const key = canonicalDocumentKey(documentKeyFor(session));
  return store.bindings.bindings.find((binding) => canonicalDocumentKey(binding.documentKey) === key) || null;
}

// DeepSeek 权限绑定必须落在可验证的文档身份与精确宿主上，不使用文档名或会话号回退。
//
// 加载项给未保存文档生成的键带宿主前缀，而且可能出现两层：
// main.js 的 wpsConnectorRuntimeDocumentKey 先返回 "wpp::runtime-<uuid>"，
// wpsConnectorDocumentKey 又拼一次宿主，得到 "wpp::wpp::runtime-<uuid>"。
// 所以这里必须把两种形态都剥干净再比较，否则未保存文档永远绑不上。
const HOST_PREFIX = /^(?:et|wpp|excel|word)::/i;
function stripHostPrefix(value) {
  let text = String(value || '').trim();
  while (HOST_PREFIX.test(text)) text = text.slice(text.indexOf('::') + 2);
  return text;
}

export function trustedDocumentIdentity(session) {
  const host = normalizeHost(session?.host);
  if (!['et', 'wpp', 'excel', 'word'].includes(host) || !session?.sessionId) return null;
  const key = stripHostPrefix(session.documentKey);
  const runtime = stripHostPrefix(session.documentIdentity?.runtimeKey);
  const isPath = /^(?:\/|[A-Za-z]:[\\/]|\\\\)/.test(key);
  const isUrl = /^(?:https?|file):\/\//i.test(key);
  const isRuntime = /^runtime-[A-Za-z0-9-]+$/.test(key) && key === runtime;
  if (!key || !(isPath || isUrl || isRuntime)) return null;
  return { host, documentKey: key, sessionId: String(session.sessionId) };
}

export function agentStateKey(session, provider) {
  if (normalizeAgentProvider(provider) === 'deepseek') {
    const identity = trustedDocumentIdentity(session);
    return identity ? `deepseek:v2::${JSON.stringify([identity.host, identity.documentKey])}` : '';
  }
  return `${normalizeAgentProvider(provider)}::${canonicalDocumentKey(documentKeyFor(session))}`;
}

export function normalizeAgentProvider(provider) {
  const text = String(provider || '').toLowerCase();
  if (text === 'zcode') return 'zcode';
  if (text === 'deepseek') return 'deepseek';
  return 'codex';
}

/** 某个文档在某个对话提供方下记住的对话。 */
export function savedAgentThread(store, session, provider) {
  const key = agentStateKey(session, provider);
  if (!key) return null;
  const saved = store.agentProviderState.threads[key] || null;
  if (normalizeAgentProvider(provider) === 'deepseek') {
    const identity = trustedDocumentIdentity(session);
    if (!identity || saved?.sessionId !== identity.sessionId || saved?.host !== identity.host || saved?.documentKey !== identity.documentKey) return null;
  }
  return saved;
}

// Legacy or stale records are occupancy, never implicit authorization.
export function deepseekBindingStatus(store, session, identity) {
  const key = agentStateKey(session, 'deepseek');
  if (!key) return 'invalid-document';
  const raw = store.agentProviderState.threads[key];
  const legacyKey = `deepseek::${canonicalDocumentKey(documentKeyFor(session))}`;
  if (!raw) return store.agentProviderState.threads[legacyKey] || findBindingForSession(store, session) ? 'legacy' : 'unbound';
  const saved = savedAgentThread(store, session, 'deepseek');
  if (!saved || !saved.projectId || !saved.threadId) return 'legacy';
  return identity && saved.threadId === identity.threadId && saved.projectId === identity.projectId ? 'this-thread' : 'other-thread';
}

/** 写入某个文档在某个提供方下的对话绑定。 */
export function saveAgentThread(store, session, provider, value = {}) {
  const normalized = normalizeAgentProvider(provider);
  const key = agentStateKey(session, normalized);
  if (!key) throw { code: 'DOCUMENT_IDENTITY_REQUIRED', status: 409, message: '文档身份不可靠，无法安全绑定；请先保存文档或重新打开加载项。' };
  const previous = store.agentProviderState.threads[key] || {};
  const now = new Date().toISOString();
  const identity = normalized === 'deepseek' ? trustedDocumentIdentity(session) : {};
  store.agentProviderState.threads[key] = {
    ...previous, ...value, ...identity, agentProvider: normalized,
    createdAt: previous.createdAt || now, updatedAt: now,
  };
  return store.agentProviderState.threads[key];
}

export function deleteAgentThread(store, session, provider) {
  delete store.agentProviderState.threads[agentStateKey(session, provider)];
}

// 旧规则下的 DSH 记录按文档路径存，键是 deepseek::<文档键>。它没有项目编号，认不出属于哪个对话；
// 用当前对话重新绑定或解绑时一起清掉，否则面板会一直显示「旧绑定」。
export function clearLegacyDeepseekRecord(store, session) {
  const key = `deepseek::${canonicalDocumentKey(documentKeyFor(session))}`;
  const had = Boolean(store.agentProviderState.threads[key]);
  delete store.agentProviderState.threads[key];
  return had;
}

// ── 持久化 ──────────────────────────────────────────────────────────────
export async function loadBindings(store) {
  try {
    const raw = await readFile(bindingsPath, 'utf8');
    const json = JSON.parse(raw);
    store.bindings = { bindings: Array.isArray(json.bindings) ? json.bindings : [] };
  } catch {
    store.bindings = { bindings: [] };
  }
  try {
    const raw = await readFile(agentProviderStatePath, 'utf8');
    const json = JSON.parse(raw);
    store.agentProviderState = {
      version: 1,
      threads: json?.threads && typeof json.threads === 'object' ? json.threads : {},
    };
  } catch {
    store.agentProviderState = { version: 1, threads: {} };
  }
  return store;
}

export async function persistBindings(store) {
  await mkdir(dirname(bindingsPath), { recursive: true });
  await writeFile(bindingsPath, JSON.stringify(store.bindings, null, 2), 'utf8');
}

export async function persistAgentProviderState(store) {
  await mkdir(dirname(agentProviderStatePath), { recursive: true });
  await writeFile(agentProviderStatePath, JSON.stringify(store.agentProviderState, null, 2), 'utf8');
}

// ── 增删改 ──────────────────────────────────────────────────────────────
/**
 * 保存绑定：同一个文档键只留一条，重复保存等于更新。
 * 传空值等于解除绑定。
 */
export async function upsertBinding(store, session, inputBinding) {
  const binding = normalizeBinding(inputBinding);
  if (!binding) return removeBinding(store, session);
  if (!hasProjectBinding(binding) && !binding.threadId) {
    throw {
      code: 'BINDING_TARGET_REQUIRED',
      message: '至少需要选择一个项目，或允许首次发送时创建新的 Codex 对话。',
      details: { sessionId: session.sessionId },
    };
  }
  const now = new Date().toISOString();
  const previous = findBindingForSession(store, session);
  const documentKey = documentKeyFor(session);
  const requestedBindingId = binding.bindingId || '';
  // 请求里带的绑定编号如果属于别的文档，不能拿来用，否则两个文档会串成同一条。
  const requestedIdBelongsToAnotherDocument = Boolean(requestedBindingId) && store.bindings.bindings.some(
    (item) => item.bindingId === requestedBindingId
      && canonicalDocumentKey(item.documentKey) !== canonicalDocumentKey(documentKey),
  );
  const bindingId = previous?.bindingId
    || (!requestedIdBelongsToAnotherDocument && requestedBindingId)
    || randomUUID();
  const next = {
    ...previous, ...binding, bindingId,
    documentKey,
    host: session.host,
    documentName: session.documentName,
    documentIdentity: session.documentIdentity || null,
    createdAt: previous?.createdAt || now,
    updatedAt: now,
  };
  const index = store.bindings.bindings.findIndex(
    (item) => canonicalDocumentKey(item.documentKey) === canonicalDocumentKey(next.documentKey),
  );
  if (index >= 0) store.bindings.bindings[index] = next;
  else store.bindings.bindings.push(next);
  await persistBindings(store);
  session.binding = next;
  return next;
}

/** 解除绑定：按文档键删，同时清掉会话上记着的绑定编号对应的条目。 */
export async function removeBinding(store, session) {
  const key = canonicalDocumentKey(documentKeyFor(session));
  const before = store.bindings.bindings.length;
  store.bindings.bindings = store.bindings.bindings.filter(
    (binding) => canonicalDocumentKey(binding.documentKey) !== key && binding.bindingId !== session.binding?.bindingId,
  );
  const removed = store.bindings.bindings.length !== before;
  if (removed) await persistBindings(store);
  session.binding = null;
  return removed;
}

export { normalizeText };
