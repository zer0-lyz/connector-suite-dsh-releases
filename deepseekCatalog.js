// DSH Host-owned directory; never infer workspace membership from a path.
export async function readDeepseekCatalog(ctx, signal) {
  const registry = ctx?.workspaceRegistry;
  const controller = ctx?.sessionController;
  if (!registry || !controller || typeof registry.list !== 'function' || typeof controller.list !== 'function') {
    throw { code: 'DEEPSEEK_CATALOG_UNAVAILABLE', status: 503, message: 'DSH 工作区或会话目录服务不可用。' };
  }
  const workspaces = registry.list();
  const { items } = await controller.list({}, signal || new AbortController().signal);
  const sessions = new Map(items.map(item => [String(item.sessionId), item]));
  const archived = new Set((registry.archivedSessionIds || []).map(String));
  const projects = [];
  const threads = [];
  for (const workspace of workspaces) {
    const projectId = String(workspace.id);
    const path = String(workspace.path);
    const projectName = String(workspace.title);
    projects.push({ projectId, projectName, label: projectName, projectPath: path, path });
    for (const id of workspace.sessionIds) {
      const threadId = String(id);
      const item = sessions.get(threadId);
      if (!item || archived.has(threadId) || item.origin === 'subagent' || item.parentSessionId || item.blank) continue;
      // DSH titleProjectionDefinition wire view is string | null, not a snapshot object.
      const projectedTitle = item.projections?.values?.title;
      const title = typeof projectedTitle === 'string' && projectedTitle.trim() ? projectedTitle : threadId;
      threads.push({ threadId, id: threadId, title, threadTitle: title, projectId, projectName, projectPath: path, cwd: path, updatedAt: item.updatedAt });
    }
  }
  return { projects, threads, updatedAt: new Date().toISOString(), source: 'dsh-workspace-registry + session-controller' };
}

/**
 * 把一个对话号解析成「哪个项目里的哪个对话」。
 *
 * 绑定必须落在项目+对话这一对上，只记对话号不够：面板发来的 threadId 是请求体里的字段，
 * 不校验就等于谁都能声称自己是某个对话。目录只验证归属，不认证调用者；
 * 只有宿主工具执行上下文给出的对话号才可用于授权。
 *
 * 和 readDeepseekCatalog 的区别：那里是给面板下拉框看的清单，会过滤掉子代理、空白、
 * 已归档的对话；这里是给绑定做身份校验，当前打开的对话即使是空白新对话也必须能解析出来，
 * 否则用户在新对话里就绑不了文档。所以只按「这个对话号属于哪个工作区」判断。
 */
export async function resolveThreadIdentity(ctx, threadId, signal) {
  const registry = ctx?.workspaceRegistry;
  const controller = ctx?.sessionController;
  if (!registry || !controller || typeof registry.list !== 'function' || typeof controller.list !== 'function') {
    throw { code: 'THREAD_IDENTITY_UNAVAILABLE', status: 503, message: 'DSH 工作区或会话目录服务不可用，无法确认当前对话属于哪个项目。' };
  }
  const wanted = String(threadId || '').trim();
  if (!wanted) {
    throw { code: 'NO_THREAD', status: 400, message: '当前没有打开的对话。请先打开或新建一个对话，再绑定文档。', details: {} };
  }
  const workspaces = registry.list();
  const { items } = await controller.list({}, signal || new AbortController().signal);
  const sessions = new Map(items.map(item => [String(item.sessionId), item]));
  const owners = workspaces.filter(workspace => (workspace.sessionIds || []).map(String).includes(wanted));
  if (owners.length !== 1 || !sessions.has(wanted)) {
    throw { code: owners.length > 1 ? 'THREAD_IDENTITY_AMBIGUOUS' : 'THREAD_NOT_FOUND', status: 409, message: '无法唯一确认对话及其所属项目。' };
  }
  for (const workspace of owners) {
    const item = sessions.get(wanted);
    if (!workspace.id || !workspace.path) throw { code: 'THREAD_IDENTITY_UNAVAILABLE', status: 503, message: '对话所属项目身份不完整。' };
    // DSH titleProjectionDefinition wire view is string | null, not a snapshot object.
    const projectedTitle = item?.projections?.values?.title;
    const threadTitle = typeof projectedTitle === 'string' && projectedTitle.trim() ? projectedTitle : wanted;
    const projectPath = String(workspace.path);
    return {
      threadId: wanted,
      threadTitle,
      projectId: String(workspace.id),
      projectName: String(workspace.title),
      projectPath,
      threadCwd: projectPath,
    };
  }
  throw {
    code: 'THREAD_NOT_FOUND',
    status: 404,
    message: '在 DSH 里找不到这个对话，无法确认它属于哪个项目。请刷新面板后重试。',
    details: { threadId: wanted },
  };
}
