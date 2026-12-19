// 工具执行：选定会话 → 命令入队 → 等加载项回传。
// 选会话的规则与错误码和旧 bridge 完全一致，这样旧插件和加载项的行为不会变。
import {
  config, enqueueCommand, waitForCommand, expectedHostForTool,
  pruneOfflineSessions, publicSession, canonicalDocumentKey, documentKeyFor, reconcileLateReceipt,
} from './sessionStore.js';
import {
  bindingMatches, crossThreadSessionAccessAllowed, findBindingForSession,
  hasBindingSelector, requestedBinding, savedAgentThread, deepseekBindingStatus,
} from './bindingStore.js';

/** 状态码映射：和旧 bridge 一致。 */
export function statusForError(error) {
  if (Number.isFinite(Number(error?.status))) return Number(error.status);
  const code = String(error?.code || '');
  if (code === 'AGENT_ORIGIN_REFUSED') return 403;
  if ([
    'SESSION_HOST_MISMATCH', 'SESSION_BINDING_MISMATCH', 'BINDING_MISMATCH',
    'SESSION_BINDING_REQUIRED', 'PROJECT_BINDING_REQUIRED', 'SESSION_OFFLINE',
    'SESSION_WAITING_FOR_DOCUMENT', 'AMBIGUOUS_SESSION', 'AGENT_THREAD_BINDING_REQUIRED',
    'AGENT_TURN_ACTIVE', 'AGENT_DESKTOP_SYNC_REQUIRED',
    // 幂等与回执冲突：请求本身没问题，是"这次调用不能当成新调用执行"。
    'IDEMPOTENCY_CONFLICT', 'IDEMPOTENCY_RESULT_EVICTED',
    'RECEIPT_CONFLICT', 'RECEIPT_NOT_ACCEPTED', 'RECEIPT_WITHOUT_DISPATCH',
    'COMMAND_SESSION_MISMATCH', 'COMMAND_DOCUMENT_MISMATCH', 'COMMAND_TOOL_MISMATCH',
    'RECONCILE_NOT_APPLICABLE', 'RECONCILE_ALREADY_DONE', 'RECONCILE_RECEIPT_NOT_FOUND',
    'RECONCILE_SESSION_MISSING', 'RECONCILE_SESSION_MISMATCH', 'COMMAND_ABANDONED',
  ].includes(code) || code.endsWith('_REFUSED')) return 409;
  if (code === 'INVALID_ARGUMENT' || code === 'INVALID_ADDRESS' || code === 'ET_RANGE_SIZE_MISMATCH') return 400;
  if (code.endsWith('_NOT_FOUND') || code === 'AGENT_TURN_NOT_FOUND') return 404;
  if (code === 'HOST_UNSUPPORTED') return 501;
  if (code === 'COMMAND_TIMEOUT') return 504;
  if (code === 'TABLE_SYNC_CANCELLED') return 409;
  return 500;
}

/**
 * 幂等键的授权域。同一个请求号在不同授权域里不是同一次调用：
 * 面板直连、对话工具、DeepSeek 对话入口必须各算各的，否则跨入口重放会被误当成同一次调用而静默吞掉。
 */
function bindingAuthScope(session) {
  const binding = session?.binding || {};
  const anchor = binding.bindingId || binding.projectPath || binding.projectId
    || binding.threadId || binding.conversationId || session.sessionId;
  return `binding:${anchor}`;
}

const candidateBrief = (session) => ({
  sessionId: session.sessionId,
  host: session.host,
  documentName: session.documentName,
});

const candidateWithBinding = (session) => ({ ...candidateBrief(session), binding: session.binding || null });

/** 找一个在线且宿主匹配的会话（给不需要绑定校验的底层工具用）。 */
export function findOnlineHostSession(store, expectedHost, sessionId) {
  pruneOfflineSessions(store);
  const items = [...store.sessions.values()].filter((session) => session.status === 'online');
  if (sessionId) return items.find((session) => session.sessionId === sessionId) || null;
  if (!expectedHost) return items[0] || null;
  return items.find((session) => String(session.host || '').startsWith(expectedHost)) || null;
}

export function assertSessionHost(session, expectedHostPrefix, toolName) {
  if (!expectedHostPrefix || String(session.host || '').startsWith(expectedHostPrefix)) return;
  throw {
    code: 'SESSION_HOST_MISMATCH',
    message: `${toolName} requires a ${expectedHostPrefix} session, but ${session.sessionId} is ${session.host}.`,
    details: { sessionId: session.sessionId, expectedHost: expectedHostPrefix, actualHost: session.host },
  };
}

/**
 * 选定要执行工具的会话。
 * 规则：给了会话号就用它并校验绑定；没给就按绑定筛在线会话。
 */
export function selectSession(store, input = {}, expectedHostPrefix, toolName = 'tool') {
  const requested = requestedBinding(input);

  if (input.sessionId) {
    const session = store.sessions.get(input.sessionId);
    if (session && !session.binding && !(requested && bindingMatches(store, session, requested))) {
      throw {
        code: 'PROJECT_BINDING_REQUIRED',
        message: '当前 WPS 文档尚未绑定 Codex 项目，不能执行 ' + toolName + '。请先在 WPS Connector 面板保存项目绑定。',
        details: { sessionId: session.sessionId, documentName: session.documentName },
      };
    }
    if (session?.binding && !requested) {
      throw {
        code: 'SESSION_BINDING_REQUIRED',
        message: `Session ${session.sessionId} is bound to a Codex project/thread. Provide matching bindingId, projectId/threadId, or binding to use it.`,
        details: { sessionId: session.sessionId, actualBinding: session.binding || null },
      };
    }
    if (session?.binding && requested && !hasBindingSelector(requested)) {
      throw {
        code: 'PROJECT_BINDING_REQUIRED',
        message: '请提供项目或对话绑定信息（项目、对话或 bindingId）。',
        details: { sessionId: session.sessionId },
      };
    }
    if (session && requested && !bindingMatches(store, session, requested)
      && !crossThreadSessionAccessAllowed(session, requested, true)) {
      throw {
        code: 'SESSION_BINDING_MISMATCH',
        message: `Session ${session.sessionId} is not bound to the requested Codex project/thread. 可执行任一处理：① 调用 wps.save_binding 以当前身份接管该会话绑定（等同面板"保存绑定"）；② 在参数中携带 actualBinding.projectPath/projectId 走项目级匹配；③ 在 WPS Connector 面板为目标文档重新保存绑定。`,
        details: {
          sessionId: session.sessionId,
          requestedBinding: requested,
          actualBinding: session.binding || null,
          aliases: ['BINDING_MISMATCH'],
          nextActions: [
            '调用 wps.save_binding {sessionId, projectName?, projectPath?, projectId?} 接管绑定',
            '按 actualBinding.projectPath/projectId 传参走项目级匹配',
            '或在 WPS Connector 面板重新保存绑定',
          ],
        },
      };
    }
    return session;
  }

  pruneOfflineSessions(store);
  const candidates = [...store.sessions.values()]
    .filter((session) => session.status === 'online')
    .filter((session) => !expectedHostPrefix || String(session.host || '').startsWith(expectedHostPrefix));

  if (!requested) {
    throw {
      code: 'PROJECT_BINDING_REQUIRED',
      message: '执行 ' + toolName + ' 前必须先绑定 Codex 项目。',
      details: { candidateCount: candidates.length, candidates: candidates.map(candidateBrief) },
    };
  }
  if (!hasBindingSelector(requested)) {
    throw {
      code: 'PROJECT_BINDING_REQUIRED',
      message: '请提供项目或对话绑定信息后再执行 ' + toolName + '.',
      details: { requestedBinding: requested },
    };
  }

  const matches = candidates.filter((session) => bindingMatches(store, session, requested));
  if (requested && !matches.length) {
    const waiting = [...store.sessions.values()]
      .filter((session) => !expectedHostPrefix || String(session.host || '').startsWith(expectedHostPrefix))
      .filter((session) => bindingMatches(store, session, requested));
    if (waiting.length) {
      const latest = waiting.sort((a, b) => Date.parse(b.lastSeenAt || 0) - Date.parse(a.lastSeenAt || 0))[0];
      throw {
        code: 'SESSION_WAITING_FOR_DOCUMENT',
        message: `The target document is bound but not currently executable. Switch back to the bound WPS document, then retry ${toolName}.`,
        details: {
          requestedBinding: requested,
          sessionId: latest.sessionId,
          documentName: latest.documentName,
          documentKey: latest.documentKey,
          lastSeenAt: latest.lastSeenAt,
          displayStatus: latest.status === 'online' ? '当前可执行' : (latest.binding ? '等待切回绑定文档' : '离线'),
        },
      };
    }
    throw {
      code: 'SESSION_BINDING_REQUIRED',
      message: `No online WPS session is bound to the requested Codex project/thread for ${toolName}.`,
      details: {
        requestedBinding: requested,
        candidateCount: candidates.length,
        candidates: candidates.map(candidateWithBinding),
      },
    };
  }

  const explicitDocumentSelector = Boolean(input.documentKey || input.documentName || input.bindingId);
  if (matches.length > 1 && !explicitDocumentSelector) {
    throw {
      code: 'AMBIGUOUS_SESSION',
      message: `${toolName} matched multiple online ${expectedHostPrefix || 'WPS'} documents. Provide sessionId, documentKey, documentName, or bindingId.`,
      details: {
        requestedBinding: requested,
        candidates: matches.map((session) => ({
          ...candidateBrief(session),
          documentKey: session.documentKey,
          binding: session.binding || null,
        })),
      },
    };
  }
  return matches.sort((a, b) => Date.parse(b.lastSeenAt || 0) - Date.parse(a.lastSeenAt || 0))[0];
}

/**
 * 把一条工具命令交给加载项执行并等结果。
 * 不需要绑定校验的底层工具传 requireBinding=false。
 */
export async function dispatchToSession(store, toolName, input = {}, { requireBinding = true } = {}) {
  const expectedHost = expectedHostForTool(toolName);
  let session;
  if (requireBinding) {
    session = selectSession(store, input, expectedHost, toolName);
    if (!session) throw { code: 'SESSION_NOT_FOUND', message: `No online WPS session found for ${toolName}.` };
  } else {
    session = findOnlineHostSession(store, expectedHost, input?.sessionId);
    if (!session) throw { code: 'SESSION_NOT_FOUND', message: `No online WPS session found for ${toolName}.` };
  }
  assertSessionHost(session, expectedHost, toolName);
  pruneOfflineSessions(store);
  if (session.status !== 'online') {
    if (session.binding) {
      throw {
        code: 'SESSION_WAITING_FOR_DOCUMENT',
        message: `Session ${session.sessionId} is bound but not currently executable. Switch back to ${session.documentName || 'the bound WPS document'}, then retry.`,
        details: {
          sessionId: session.sessionId, toolName, requestedArgs: input,
          lastSeenAt: session.lastSeenAt, documentName: session.documentName,
          documentKey: session.documentKey, displayStatus: '等待切回绑定文档',
        },
      };
    }
    throw {
      code: 'SESSION_OFFLINE',
      message: `Session ${session.sessionId} is offline. Reopen the WPS Connector pane for this document.`,
      details: {
        sessionId: session.sessionId, toolName, requestedArgs: input,
        lastSeenAt: session.lastSeenAt, documentName: session.documentName,
        documentKey: session.documentKey,
      },
    };
  }
  // 授权域跟着入口走：需要绑定校验的走绑定域，面板直连走 pane 域。
  const command = enqueueCommand(store, session, toolName, input, {
    authScope: requireBinding ? bindingAuthScope(session) : 'pane',
  });
  const result = await waitForCommand(command);
  return { commandId: command.commandId, sessionId: session.sessionId, ...result };
}

// Agent 工具只能使用宿主传入的可信对话身份，不能借用通用项目回退。
// 路由字段不下发给加载项；sessionId 仅用于在已授权集合中选文档。
const AGENT_ROUTING_KEYS = new Set([
  'threadId', 'conversationId', 'projectId', 'projectName', 'projectPath',
  'threadCwd', 'threadTitle', 'documentRole', 'bindingId', 'documentKey',
  'documentName', 'documentIdentity', 'binding', 'host', 'agentProvider',
]);

export async function dispatchToAgentSession(store, toolName, input = {}, identity) {
  const trustedThreadId = identity?.threadId;
  if (typeof trustedThreadId !== 'string' || !trustedThreadId.trim()) {
    throw { code: 'AGENT_THREAD_BINDING_REQUIRED', message: '无法确认当前 DeepSeek 对话身份。' };
  }
  if (!input || typeof input !== 'object' || Array.isArray(input)) {
    throw { code: 'INVALID_ARGUMENT', message: '工具参数必须是对象。' };
  }
  const expectedHost = expectedHostForTool(toolName);
  if (!expectedHost) throw { code: 'HOST_UNSUPPORTED', message: `Unsupported agent tool: ${toolName}` };
  pruneOfflineSessions(store);
  const bound = [...store.sessions.values()].filter((session) =>
    String(session.host || '').startsWith(expectedHost)
    && deepseekBindingStatus(store, session, identity) === 'this-thread');
  const candidates = bound.filter((session) => session.status === 'online');
  const matches = input.sessionId
    ? candidates.filter((session) => session.sessionId === input.sessionId)
    : candidates;
  if (matches.length !== 1) {
    const offline = bound.filter((session) => session.status !== 'online' && (!input.sessionId || session.sessionId === input.sessionId));
    throw {
      code: matches.length ? 'AMBIGUOUS_SESSION' : offline.length ? 'SESSION_OFFLINE' : 'DEEPSEEK_BOUND_SESSION_NOT_FOUND',
      message: matches.length ? '多个文档绑定了当前对话，请指定文档。' : offline.length ? '绑定到当前对话的文档会话已离线，请重新打开连接器。' : '没有找到绑定当前 DeepSeek 对话的文档。',
      details: { count: matches.length, ...(offline.length ? { offlineSessions: offline.map((session) => ({ sessionId: session.sessionId, lastSeenAt: session.lastSeenAt || null })) } : {}) },
    };
  }
  const session = matches[0];
  const safeInput = Object.fromEntries(Object.entries(input).filter(([key]) => !AGENT_ROUTING_KEYS.has(key)));
  const command = enqueueCommand(store, session, toolName, { ...safeInput, sessionId: session.sessionId, threadId: trustedThreadId }, {
    authScope: `agent:${trustedThreadId}`,
  });
  const result = await waitForCommand(command);
  return { commandId: command.commandId, sessionId: session.sessionId, ...result };
}

// Only commands dispatched by this exact agent thread and still bound to it are visible.
export function agentCommands(store, identity) {
  if (!identity?.threadId || !identity?.projectId) return [];
  return [...store.commands.values()].filter((command) => {
    const session = store.sessions.get(command.sessionId);
    return command.authScope === `agent:${identity.threadId}` && session
      && deepseekBindingStatus(store, session, identity) === 'this-thread';
  });
}

export function reconcileAgentCommand(store, identity, args = {}) {
  if (!args || typeof args !== 'object' || Array.isArray(args)
    || typeof args.commandId !== 'string' || !args.commandId.trim()
    || !['accept', 'abandon'].includes(args.decision)
    || args.confirmed !== true
    || (args.decision === 'accept' && (typeof args.digest !== 'string' || !args.digest.trim()))
    || (args.decision === 'abandon' && (typeof args.reason !== 'string' || !args.reason.trim() || args.confirmedStopped !== true))) {
    throw { code: 'INVALID_ARGUMENT', message: '须提供命令号、decision、confirmed=true；accept 须指定回执 digest，abandon 须说明原因。' };
  }
  const command = agentCommands(store, identity).find((item) => item.commandId === args.commandId);
  if (!command) throw { code: 'COMMAND_NOT_FOUND', message: '没有找到当前对话可访问的命令。' };
  if (args.decision === 'accept') {
    const session = store.sessions.get(command.sessionId);
    const target = canonicalDocumentKey(command.target?.documentKey || '');
    const current = canonicalDocumentKey(documentKeyFor(session));
    if (!target || !current || target !== current) {
      throw { code: 'RECONCILE_SESSION_MISMATCH', message: '无法确认原命令与当前会话指向同一文档，写锁保持不变。' };
    }
  }
  return { commandId: command.commandId, ...reconcileLateReceipt(store, command, { decision: args.decision, digest: args.digest, reason: args.reason, confirmedStopped: args.confirmedStopped }) };
}

// ── DeepSeek 对话入口 ───────────────────────────────────────────────────
/** DSH 对话能调用的工具白名单（与旧 bridge 一致）。 */
export const DEEPSEEK_ALLOWED_TOOLS = new Set([
  'et.read_selection', 'et.list_worksheets', 'et.read_range', 'et.read_used_range', 'et.write_range',
  'et.write_blocks', 'et.format_range', 'et.format_range_batch', 'et.verify_range', 'et.save_workbook',
  'wpp.read_selection', 'wpp.read_document_text', 'wpp.find_text', 'wpp.replace_text',
  'wpp.read_table', 'wpp.write_table_cell', 'wpp.save_document',
]);

/** 不允许从参数里覆盖身份字段。 */
const IDENTITY_KEYS = ['threadId', 'conversationId', 'projectId', 'projectPath', 'binding', 'documentKey'];

/** 列出绑定了某个 DSH 对话的在线文档。 */
export function deepseekSessions(store, threadId) {
  if (!threadId) throw { code: 'DEEPSEEK_INVALID_REQUEST', message: '缺少 DeepSeek 对话身份。' };
  pruneOfflineSessions(store);
  const matches = [...store.sessions.values()].filter(
    (session) => session.status === 'online' && savedAgentThread(store, session, 'deepseek')?.threadId === threadId,
  );
  return matches.map((session) => ({
    sessionId: session.sessionId,
    host: session.host,
    documentName: session.documentName,
    documentKey: session.documentKey,
    availability: session.status === 'online' ? 'executable' : (session.binding ? 'waiting_for_document' : 'offline'),
  }));
}

/** DSH 对话调用文档工具：按对话号找文档，不需要额外绑定参数。 */
export async function deepseekTool(store, body = {}) {
  const threadId = String(body.threadId || '');
  const toolName = String(body.tool || '');
  if (!threadId || !DEEPSEEK_ALLOWED_TOOLS.has(toolName) || !body.input
    || typeof body.input !== 'object' || Array.isArray(body.input)) {
    throw { code: 'DEEPSEEK_INVALID_REQUEST', message: 'DeepSeek 工具请求无效或不受支持。' };
  }
  if (IDENTITY_KEYS.some((key) => Object.hasOwn(body.input, key))) {
    throw { code: 'DEEPSEEK_IDENTITY_OVERRIDE', message: '不能覆盖当前 DeepSeek 对话或文档绑定。' };
  }
  pruneOfflineSessions(store);
  const expectedHost = expectedHostForTool(toolName);
  const candidates = [...store.sessions.values()].filter(
    (session) => session.status === 'online'
      && savedAgentThread(store, session, 'deepseek')?.threadId === threadId
      && String(session.host || '').startsWith(expectedHost),
  );
  const matches = body.input.sessionId
    ? candidates.filter((session) => session.sessionId === body.input.sessionId)
    : candidates;
  if (matches.length !== 1) {
    throw {
      code: matches.length ? 'AMBIGUOUS_SESSION' : 'DEEPSEEK_BOUND_SESSION_NOT_FOUND',
      message: matches.length ? '多个文档绑定了当前对话，请指定文档。' : '没有找到绑定当前 DeepSeek 对话的在线文档。',
      details: { count: matches.length },
    };
  }
  const session = matches[0];
  assertSessionHost(session, expectedHost, toolName);
  const command = enqueueCommand(store, session, toolName, { ...body.input, sessionId: session.sessionId, threadId }, {
    authScope: `deepseek:${threadId}`,
  });
  const result = await waitForCommand(command);
  return { commandId: command.commandId, sessionId: session.sessionId, ...result };
}

// ── 面板直连入口 ────────────────────────────────────────────────────────
/** 按会话号执行工具（面板或内部调用），不校验项目绑定。 */
export async function runToolOnSession(store, toolName, input = {}) {
  return dispatchToSession(store, toolName, input, { requireBinding: false });
}

export { publicSession, config };
