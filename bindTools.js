// 对话侧绑定：让用户不用回到 WPS/Office 面板，直接在 DSH 对话里选文档并绑定。
//
// 原版要求"先在面板里点保存项目绑定"，对新人是一道看不见的门槛。
// 这里把绑定搬到对话里：列出正在打开的文档 → 选一个 → 存成"这个对话绑了这个文档"。
//
// 数据存在插件自己的会话库里（sessionStore + bindingStore），不再经过本机另装的
// 原版后台。所以：
//   · 加载项、面板、对话三边看到的是同一份绑定（都读同一个 store）
//   · 插件不用再转发 HTTP，也就不会因为原版后台没开而绑不上
//   · 绑完之后文档工具走 runTool()，会话和绑定是同一份数据，不会两边打架
import { ensureLoaded, _store as store } from './routes.js';
import { pruneOfflineSessions } from './sessionStore.js';
import {
  upsertBinding, removeBinding, persistAgentProviderState,
  saveAgentThread, deleteAgentThread, savedAgentThread, findBindingForSession,
  agentStateKey, trustedDocumentIdentity, clearLegacyDeepseekRecord,
} from './bindingStore.js';
import { bridgeIdForHost } from './legacyBridge.js';
import { resolveThreadIdentity } from './deepseekCatalog.js';
import { deepseekBindingStatus } from './bindingStore.js';
import { reconcileAgentCommand } from './toolRunner.js';

const HOST_LABEL = { et: 'WPS 表格', wpp: 'WPS 文字', excel: 'Excel', word: 'Word' };

function hostLabel(host) {
  const key = String(host || '').split('.')[0].toLowerCase();
  return HOST_LABEL[key] || String(host || '未知');
}

function withLabel(document) {
  return { ...document, hostLabel: hostLabel(document.host) };
}

function getTools(ctx) {
  try { return typeof ctx.get === 'function' ? ctx.get('tools') : null; } catch { return null; }
}

function threadIdOf(exec) {
  const id = exec?.agent?.session?.id;
  if (!id) throw new Error('无法确认当前 DeepSeek 对话身份');
  return String(id);
}

/** 插件自己的会话库里在线的会话。 */
function onlineSessions() {
  pruneOfflineSessions(store);
  return [...store.sessions.values()].filter((session) => session.status === 'online');
}

/**
 * 会话对外的简要形态。
 * boundToThisThread 由调用方按当前对话补上，这里先给 false 占位。
 */
function toBrief(session) {
  return {
    sessionId: session.sessionId,
    bridge: bridgeIdForHost(session.host),
    host: session.host,
    documentName: session.documentName || '（未命名）',
    documentKey: session.documentKey || '',
    status: session.status,
    boundToThisThread: false,
  };
}

/**
 * 某个会话是不是绑在当前对话上。
 * 只认 deepseek 这一个提供方：绑定的含义就是"这个 DSH 对话能操作这个文档"，
 * 面板上保存的项目绑定（session.binding）是另一回事，不能混。
 */
function isBoundTo(session, identity) {
  return deepseekBindingStatus(store, session, identity) === 'this-thread';
}

async function listOnlineDocuments() {
  await ensureLoaded();
  return onlineSessions().map(toBrief);
}

async function listBoundDocuments(identity) {
  await ensureLoaded();
  return onlineSessions().filter((session) => isBoundTo(session, identity)).map(toBrief);
}

/** 列出当前在线、且可绑定的文档，并标出哪些已绑定到本对话。 */
export async function listDocuments({ threadId, identity, claimedProjectId, catalog = null }) {
  const [online, bound] = await Promise.all([
    listOnlineDocuments(),
    listBoundDocuments(identity),
  ]);
  const boundIds = new Set(bound.map((item) => item.sessionId));
  const threadTitles = new Map((catalog?.threads || []).map((t) => [String(t.threadId), t.threadTitle]));
  const documents = online.map((document) => withLabel({
    ...document,
    boundToThisThread: boundIds.has(document.sessionId),
    ownership: deepseekBindingStatus(store, store.sessions.get(document.sessionId), identity),
    ...(identity?.threadId && identity?.projectId && identity.threadId === threadId
      && deepseekBindingStatus(store, store.sessions.get(document.sessionId), identity) === 'legacy'
      ? { bindingDiagnostic: {
        code: 'LEGACY_BINDING_BLOCKED',
        reason: '检测到旧版、缺失必要信息或已失效的绑定记录；无法验证其归属，因此不能自动接管。',
        hint: '请先停止相关加载项及连接器，备份插件绑定状态；由有权限的用户检查记录及所属对话。旧版或失效记录可能无法通过普通解绑工具解除；请联系管理员核实，勿直接删除、迁移或覆盖绑定文件。处理后重新打开文档并列出，再尝试绑定。',
      } } : {}),
    claimedOwnership: (() => {
      const session = store.sessions.get(document.sessionId);
      const saved = savedAgentThread(store, session, 'deepseek');
      if (!saved?.projectId) return deepseekBindingStatus(store, session, null);
      if (!claimedProjectId || !threadId) return 'unknown';
      return saved.threadId === String(threadId) && saved.projectId === String(claimedProjectId) ? 'this-claimed-thread' : 'other-thread';
    })(),
    // 被别的对话绑走时，把那个对话的标题一并给出，面板据此显示"被哪个对话绑定"。
    ownerThreadLabel: (() => {
      const session = store.sessions.get(document.sessionId);
      const saved = savedAgentThread(store, session, 'deepseek');
      if (!saved?.projectId || !saved.threadId) return '';
      return threadTitles.get(String(saved.threadId)) || String(saved.threadId);
    })(),
  }));
  return { ok: true, threadId, documents, count: documents.length };
}

/**
 * 把绑定记录整理成面板要显示的一条文档。
 *
 * 绑定记录本身只有文档标识（主机 + 路径/网址），没有文件名，文件名从在线会话补；
 * 文档已经关掉时补不到，面板就只显示文档标识。
 */
function bindingEntry(store, key, saved, online, catalog) {
  let documentKey = saved.documentKey || '';
  try {
    const parsed = JSON.parse(String(key).slice('deepseek:v2::'.length));
    if (Array.isArray(parsed) && parsed[1]) documentKey = String(parsed[1]);
  } catch (_) {}
  const host = String(saved.host || '').toLowerCase();
  const session = online.find((s) => trustedDocumentIdentity(s)?.documentKey === documentKey) || null;
  const threads = new Map((catalog?.threads || []).map((t) => [String(t.threadId), t]));
  const projects = new Map((catalog?.projects || []).map((p) => [String(p.projectId), p]));
  const projectId = saved.projectId ? String(saved.projectId) : '';
  const threadId = saved.threadId ? String(saved.threadId) : '';
  // 没有项目编号的记录是新规则之前的旧绑定，归属无法确认。
  const legacy = !projectId || !threadId;
  const thread = threads.get(threadId) || null;
  return {
    host,
    hostLabel: hostLabel(saved.host),
    documentName: session?.documentName || '',
    documentKey,
    online: Boolean(session),
    sessionId: session?.sessionId || '',
    projectId,
    projectName: thread?.projectName || projects.get(projectId)?.projectName || '',
    threadId,
    threadTitle: thread?.threadTitle || '',
    // 目录里查不到的对话（已删除、已归档）只显示对话号。
    threadLabel: thread?.threadTitle || threadId,
    boundAt: saved.updatedAt || saved.createdAt || '',
    legacy,
    // 绑定记录的键。文档关闭后没有在线会话，面板只能按这个键让服务端删掉记录。
    recordKey: String(key),
  };
}

/**
 * 当前对话的绑定总览：当前对话名下绑定过的全部文档，含已经关闭的。
 *
 * 读的是绑定记录本身，不要求文档此刻在线，所以文档关掉后仍会列出来，只是标成「未打开」。
 */
export async function listThreadBindings({ threadId, identity, catalog }) {
  await ensureLoaded();
  const online = onlineSessions();
  const wanted = String(threadId || '');
  const entries = [];
  for (const [key, saved] of Object.entries(store.agentProviderState.threads || {})) {
    if (!saved || typeof saved !== 'object') continue;
    // 只看 DSH 对话这一种绑定；v2 记录的键是 deepseek:v2::["host","documentKey"]
    if (!key.startsWith('deepseek:v2::')) continue;
    if (String(saved.threadId || '') !== wanted || !saved.projectId) continue;
    const entry = bindingEntry(store, key, saved, online, catalog);
    if (identity?.projectId && String(saved.projectId) !== String(identity.projectId)) continue;
    entries.push(entry);
  }
  entries.sort((a, b) => String(b.boundAt).localeCompare(String(a.boundAt)));
  return { ok: true, threadId: wanted, bindings: entries, count: entries.length };
}

// Serialize mutations across awaits so two conversations cannot both pass occupancy checks.
let bindingMutation = Promise.resolve();
function serializeBindingMutation(operation) {
  const result = bindingMutation.then(operation);
  bindingMutation = result.catch(() => {});
  return result;
}

/** 把指定文档绑定到当前对话。sessionId 省略时要求当前只开着一个文档。 */
export function bindDocument(args) { return serializeBindingMutation(() => bindDocumentInternal(args)); }
async function bindDocumentInternal({ threadId, sessionId, threadTitle, identity, takeOver = false }) {
  if (!identity?.threadId || !identity?.projectId || identity.threadId !== threadId) throw { code: 'TRUSTED_IDENTITY_REQUIRED', status: 403, message: '请在当前 DSH 对话中使用绑定工具。' };
  const online = await listOnlineDocuments();

  let target = null;
  if (sessionId) {
    target = online.find((item) => item.sessionId === sessionId) || null;
    if (!target) {
      throw {
        code: 'SESSION_NOT_ONLINE',
        message: `没有找到在线的会话 ${sessionId}，请重新列出文档后再选。`,
        details: { sessionId, onlineCount: online.length },
      };
    }
  } else {
    if (online.length === 0) {
      throw {
        code: 'NO_DOCUMENT_OPEN',
        message: '现在没有检测到打开的 WPS 或 Office 文档。请先打开一个表格或文档，再回来绑定。',
        details: { onlineCount: 0 },
      };
    }
    if (online.length > 1) {
      throw {
        code: 'AMBIGUOUS_DOCUMENT',
        message: `检测到 ${online.length} 个打开的文档，请指定要绑定哪一个。`,
        details: { onlineCount: online.length, documents: online.map(withLabel) },
      };
    }
    target = online[0];
  }

  const session = store.sessions.get(target.sessionId);
  const wanted = { ...identity, threadTitle: String(threadTitle || identity.threadTitle || '') };
  const occupancy = deepseekBindingStatus(store, session, identity);
  // 面板上明确选择接管时，允许把绑在别的对话上的文档改绑到当前对话；旧绑定归属无法确认，仍然不能接管。
  if (occupancy !== 'unbound' && occupancy !== 'this-thread' && !(takeOver && (occupancy === 'other-thread' || occupancy === 'legacy'))) throw { code: 'DOCUMENT_BINDING_OCCUPIED', status: 409, message: '文档存在其他对话或旧版绑定，不能自动接管。其他对话的绑定请在原对话解绑；旧版或异常绑定需由用户检查并备份插件绑定状态后手动处理。', details: { occupancy } };

  // 这个文档已经绑在别的对话上时，不能直接顶掉：绑定的含义是"只有那个对话能操作它"，
  // 允许覆盖就等于让本对话能悄悄接管别人的文档。要换对话，先在原对话里解绑。
  const owner = savedAgentThread(store, session, 'deepseek')?.threadId || '';
  if (owner && owner !== wanted.threadId && !takeOver) {
    throw {
      code: 'DOCUMENT_BOUND_TO_OTHER_THREAD',
      status: 409,
      message: '这个文档已经绑定在另一个对话上。请先在那个对话里解除绑定，再绑定到当前对话。',
      details: {
        sessionId: target.sessionId,
        documentName: target.documentName || '（未命名）',
        boundThreadId: owner,
      },
    };
  }

  // 两条都要写：
  //   · session.binding 让面板、runTool 的绑定校验认这个文档
  //   · deepseek 对话记录让 runTool 能按 threadId 直接找到它（否则要用户每次带 sessionId）
  // 只写一条的后果是：面板显示已绑，但文档工具报"没有绑定当前对话的文档"。
  const binding = await upsertBinding(store, session, wanted);
  saveAgentThread(store, session, 'deepseek', wanted);
  clearLegacyDeepseekRecord(store, session);
  await persistAgentProviderState(store);

  // 每个文档各自绑、各自解，绑第二个不影响第一个。
  // 所以这里不再去清这个对话在其它文档上的绑定。

  // 绑完之后这个对话一共绑了几个：超过一个时，调用文档工具必须带 sessionId 指定是哪个，
  // 不指定会报「多个文档绑定了当前对话」。把这句话直接写在返回里，
  // 免得用户只在报错时才看到。
  const boundNow = await listBoundDocuments(identity);
  const boundCount = boundNow.length;

  return {
    ok: true,
    sessionId: target.sessionId,
    bridge: target.bridge,
    host: target.host,
    hostLabel: hostLabel(target.host),
    documentName: target.documentName || '（未命名）',
    threadId,
    boundAt: binding?.updatedAt || new Date().toISOString(),
    boundCount,
    needsSessionId: boundCount > 1,
    hint: boundCount > 1
      ? `本对话现在绑了 ${boundCount} 个文档。调用文档工具时必须带上 sessionId（本文件是 ${target.sessionId}），否则会报「多个文档绑定了当前对话」。`
      : '',
  };
}

/** 按记录键删掉一条 DSH 绑定记录。只认 deepseek:v2:: 开头的键，别的键不动。 */
function deleteBindingRecord(store, recordKey) {
  const key = String(recordKey || '');
  if (!key.startsWith('deepseek:v2::')) return false;
  const had = Boolean(store.agentProviderState.threads[key]);
  delete store.agentProviderState.threads[key];
  return had;
}

/**
 * 按记录键删掉一条 DSH 绑定记录，并顺手清掉同一个文档在面板侧留下的旧绑定。
 * 文档关闭或另存为新名字后，旧会话会离线但还留在 store 里；不清它面板侧的
 * session.binding 的话，面板记录里会留下一条孤儿，下次打开同路径的文件被判成"旧绑定"。
 */
async function releaseRecordByDocument(store, recordKey, entry) {
  const removed = deleteBindingRecord(store, recordKey);
  // 离线条目不带会话号，按文档身份找回那个离线会话。
  const wantedKey = String(entry?.documentKey || '');
  const offlineSession = (entry?.sessionId && store.sessions.get(entry.sessionId))
    || [...store.sessions.values()].find((session) => trustedDocumentIdentity(session)?.documentKey === wantedKey);
  if (offlineSession) {
    await removeBinding(store, offlineSession);
    deleteAgentThread(store, offlineSession, 'deepseek');
    clearLegacyDeepseekRecord(store, offlineSession);
  }
  await persistAgentProviderState(store);
  return removed;
}

/** 当前对话自己的 DSH 绑定记录里，会话号对得上的那一条（在线与否不限）。 */
function findOwnRecordBySessionId(store, threadId, identity, sessionId) {
  for (const [recordKey, saved] of Object.entries(store.agentProviderState.threads)) {
    if (!recordKey.startsWith('deepseek:v2::') || !saved) continue;
    if (String(saved.sessionId || '') !== String(sessionId)) continue;
    if (!saved.projectId || String(saved.projectId) !== String(identity.projectId)) continue;
    if (String(saved.threadId) !== String(threadId)) continue;
    return { recordKey, documentKey: String(saved.documentKey || ''), documentName: '', sessionId };
  }
  return null;
}

/**
 * 解除当前对话的文档绑定。
 * 给了 sessionId 只解这一个文档；不给就把这个对话绑着的文档全解掉。
 */
export function unbindDocument(args) { return serializeBindingMutation(() => unbindDocumentInternal(args)); }
async function unbindDocumentInternal({ threadId, sessionId, documentKey, identity, releaseOccupied = false }) {
  if (!identity?.threadId || !identity?.projectId || identity.threadId !== threadId) throw { code: 'TRUSTED_IDENTITY_REQUIRED', status: 403, message: '请在当前 DSH 对话中使用解绑工具。' };
  const bound = await listBoundDocuments(identity);

  // 面板「当前对话绑定总览」里解绑已经关闭的文档：没有在线会话，只能按文档身份删记录。
  // 只删当前对话自己的记录；别的对话的记录即使文档身份对得上也不动。
  if (documentKey && !sessionId) {
    const wantedKey = String(documentKey);
    const mine = await listThreadBindings({ threadId, identity });
    const entry = mine.bindings.find((b) => b.documentKey === wantedKey);
    if (!entry) throw { code: 'SESSION_NOT_BOUND', status: 409, message: '这个文档没有绑定到当前对话，不需要解绑。', details: { documentKey: wantedKey, boundCount: mine.count } };
    const removed = await releaseRecordByDocument(store, entry.recordKey, entry);
    const left = await listBoundDocuments(identity);
    return {
      ok: true, threadId, sessionId: null, documentKey: wantedKey,
      cleared: [{ sessionId: entry.sessionId || null, documentKey: wantedKey, documentName: entry.documentName || '', online: false }],
      count: removed ? 1 : 0, boundCount: left.length, needsSessionId: left.length > 1, hint: '',
    };
  }

  const wanted = sessionId ? String(sessionId) : '';
  const targets = wanted ? bound.filter((session) => session.sessionId === wanted) : bound;

  // 总览渲染时文档还在线，点下去之前它已经离线（关闭或另存为新名字）：
  // 会话不在"在线且绑定到本对话"的列表里，但记录还在。只要记录确实属于当前对话，
  // 就按记录删掉，不能报"没有绑定"——用户明明看到它绑着。
  if (wanted && !targets.length) {
    const mine = await listThreadBindings({ threadId, identity });
    // 离线条目不带会话号，按记录里存的会话号找；文档名用离线会话上的。
    const record = findOwnRecordBySessionId(store, threadId, identity, wanted);
    const entry = mine.bindings.find((b) => b.sessionId === wanted)
      || (record ? { ...record, documentName: store.sessions.get(wanted)?.documentName || '' } : null);
    if (entry) {
      const removed = await releaseRecordByDocument(store, entry.recordKey, entry);
      const left = await listBoundDocuments(identity);
      return {
        ok: true, threadId, sessionId: wanted, documentKey: entry.documentKey, offline: true,
        cleared: [{ sessionId: wanted, documentKey: entry.documentKey, documentName: entry.documentName || '', online: false }],
        count: removed ? 1 : 0, boundCount: left.length, needsSessionId: left.length > 1, hint: '',
      };
    }
  }

  // 点的是"解绑这个文档"，但它本来就没绑到本对话——不能当成成功，
  // 否则用户会以为解掉了，实际什么都没发生。
  if (wanted && !targets.length && releaseOccupied) {
    // 面板上解除"其他对话占用"：按文档身份找到那条绑定并删掉，不要求它属于当前对话。
    const session = store.sessions.get(wanted);
    if (!session) throw { code: 'SESSION_NOT_ONLINE', status: 404, message: '这个文档已经不在线了，请刷新面板后重试。' };
    await removeBinding(store, session);
    deleteAgentThread(store, session, 'deepseek');
    clearLegacyDeepseekRecord(store, session);
    await persistAgentProviderState(store);
    return {
      ok: true,
      threadId,
      sessionId: wanted,
      released: true,
      cleared: [{ sessionId: wanted, documentName: session.documentName || '' }],
      count: 1,
      boundCount: bound.length,
      needsSessionId: bound.length > 1,
      hint: '',
    };
  }
  if (wanted && !targets.length) {
    // 会话还留在 store 里但已离线：提示用户刷新后按文档解绑，而不是说它没绑定。
    const stale = store.sessions.get(wanted);
    if (stale && stale.status === 'offline') {
      throw {
        code: 'SESSION_OFFLINE',
        status: 409,
        message: '这个文档的会话已经离线，绑定记录不属于当前对话。请点面板右上角刷新后重试。',
        details: { sessionId: wanted, boundCount: bound.length },
      };
    }
    throw {
      code: 'SESSION_NOT_BOUND',
      status: 409,
      message: '这个文档没有绑定到当前对话，不需要解绑。',
      details: { sessionId: wanted, boundCount: bound.length },
    };
  }

  const cleared = [];
  for (const target of targets) {
    const session = store.sessions.get(target.sessionId);
    if (!session) continue;
    try {
      await removeBinding(store, session);
      deleteAgentThread(store, session, 'deepseek');
      clearLegacyDeepseekRecord(store, session);
      await persistAgentProviderState(store);
      cleared.push({ sessionId: target.sessionId, documentName: target.documentName || '' });
    } catch {
      // 单个解绑失败不影响其它文档。
    }
  }

  // 解完之后本对话还剩几个：剩多个时工具调用仍然必须带 sessionId，
  // 把这句话一起返回，用户不用等到报错才知道。
  const left = await listBoundDocuments(identity);
  const remaining = left.length;

  return {
    ok: true,
    threadId,
    sessionId: wanted || null,
    cleared,
    count: cleared.length,
    boundCount: remaining,
    needsSessionId: remaining > 1,
    hint: remaining > 1
      ? `本对话还剩 ${remaining} 个文档绑定着，调用文档工具时仍然要带 sessionId。`
      : '',
  };
}

/**
 * 登记三个绑定相关工具。
 * @param ctx   DSH 上下文
 * @param state 插件运行状态（与状态工具共用）
 */
export function registerBindTools(ctx, state = {}) {
  const tools = getTools(ctx);
  if (!tools || typeof tools.register !== 'function') return () => {};

  const offs = [];

  // 单个工具登记失败不能连累其它工具，所以逐个包起来。
  const add = (definition) => {
    try {
      offs.push(tools.register(definition));
    } catch (error) {
      ctx.logger?.warn?.(`connector-suite: 登记工具 ${definition.name} 失败：${error?.message || error}`);
    }
  };

  add({
    name: 'connector_suite_reconcile_command',
    isConcurrencySafe: () => false,
    description: '显式对账当前对话的超时未知命令。先用 connector_suite_status 查看回执；仅在用户明确确认后调用，accept 须指定回执 digest；abandon 须由用户明确确认原执行已经停止并提供核实依据，误判可能导致并发写入。对账不会重新执行命令。',
    parameters: {
      type: 'object',
      properties: {
        commandId: { type: 'string' },
        decision: { type: 'string', enum: ['accept', 'abandon'] },
        digest: { type: 'string', description: 'accept 所需的迟到回执 digest。' },
        reason: { type: 'string', description: 'abandon 所需的核实依据。' },
        confirmedStopped: { type: 'boolean', description: '仅当用户已明确确认原执行已经停止时才可设为 true；离线或窗口关闭本身不能证明。' },
        confirmed: { type: 'boolean', description: '仅在用户明确确认对账后传 true。' },
      },
      required: ['commandId', 'decision', 'confirmed'], additionalProperties: false,
    },
    output: { schema: { type: 'object' }, render: (_args, result) => [{ type: 'text', text: JSON.stringify(result, null, 2) }] },
    async execute(args, exec) {
      await ensureLoaded();
      const identity = await resolveThreadIdentity(ctx, threadIdOf(exec));
      return reconcileAgentCommand(store, identity, args);
    },
  });

  add({
    name: 'connector_suite_list_documents',
    isConcurrencySafe: () => true,
    description: '列出当前打开着的 WPS / Office 文档，并标出哪些已经绑定到本对话。用户想绑定文档、操作文档、或问"现在打开了什么"时先用它。',
    parameters: { type: 'object', properties: {}, additionalProperties: false },
    output: { schema: { type: 'object' }, render: (_args, result) => [{ type: 'text', text: JSON.stringify(result, null, 2) }] },
    async execute(_args, exec) {
      const identity = await resolveThreadIdentity(ctx, threadIdOf(exec));
      const result = await listDocuments({ threadId: identity.threadId, identity });
      if (!result.count) {
        result.hint = '没有检测到打开的文档。请先在 WPS 或 Office 里打开一个表格或文档，再回来绑定。';
      } else {
        result.hint = '用 connector_suite_bind_document 绑定其中一个；sessionId 省略时，只有恰好一个文档在开着才会自动选中。';
      }
      return result;
    },
  });

  add({
    name: 'connector_suite_bind_document',
    isConcurrencySafe: () => false,
    description: '把一个打开着的 WPS / Office 文档绑定到当前对话。绑定后本对话就可以直接读写这个文档，不需要再回 WPS 面板里点保存绑定。每个文档各自绑定，绑新的不会影响已经绑好的其它文档；绑了多个之后，调用文档工具时必须带 sessionId 指明是哪一个。',
    parameters: {
      type: 'object',
      properties: {
        sessionId: { type: 'string', description: '要绑定的文档会话号，来自 connector_suite_list_documents。省略时若只有一个文档开着则自动选中。' },
        threadTitle: { type: 'string', description: '可选，对话标题，仅用于在面板里显示。' },
      },
      additionalProperties: false,
    },
    output: { schema: { type: 'object' }, render: (_args, result) => [{ type: 'text', text: JSON.stringify(result, null, 2) }] },
    async execute(args, exec) {
      const identity = await resolveThreadIdentity(ctx, threadIdOf(exec));
      const result = await bindDocument({
        identity, threadId: identity.threadId,
        sessionId: args?.sessionId,
        threadTitle: args?.threadTitle,
      });
      state.lastBindAt = result.boundAt;
      state.lastBindDocument = result.documentName;
      result.next = '绑定完成，现在可以直接读写这个文档，例如"读一下 A1 到 B10"。';
      return result;
    },
  });

  add({
    name: 'connector_suite_unbind_document',
    isConcurrencySafe: () => false,
    description: '解除当前对话与 WPS / Office 文档的绑定。给了 sessionId 只解这一个文档；不给就把这个对话绑着的文档全解掉。解除后本对话不再能操作那个文档。',
    parameters: {
      type: 'object',
      properties: {
        sessionId: { type: 'string', description: '要解绑的文档会话号，来自 connector_suite_list_documents。省略时解除本对话绑着的全部文档。' },
      },
      additionalProperties: false,
    },
    output: { schema: { type: 'object' }, render: (_args, result) => [{ type: 'text', text: JSON.stringify(result, null, 2) }] },
    async execute(args, exec) {
      const identity = await resolveThreadIdentity(ctx, threadIdOf(exec));
      return unbindDocument({ identity, threadId: identity.threadId, sessionId: args?.sessionId });
    },
  });

  return () => { for (const off of offs) { try { off(); } catch {} } };
}

export { hostLabel, bridgeIdForHost };
