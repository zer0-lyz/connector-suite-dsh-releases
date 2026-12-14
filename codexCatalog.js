// Codex 项目与对话目录。
//
// 面板的「项目 / 对话」两个下拉要的是一份目录：项目名、项目路径，以及每个项目下
// 有哪些对话。这些数据都在本机 Codex 自己的存储里，插件不编造：
//   - 项目清单与排序：~/.codex/.codex-global-state.json 的 local-projects / project-order / pinned-project-ids
//   - 对话清单：~/.codex/state_5.sqlite 的 threads 表（archived=0 且 cwd 非空）
//   - 对话标题：state_5.sqlite 的 title，缺失时退回 session_index.jsonl
//   - 对话归哪个项目：thread-project-assignments，缺失时按 cwd 与项目路径精确比对
// 只读，不写 Codex 的任何文件。
import { readFile } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import { homedir } from 'node:os';
import { basename, join } from 'node:path';

const CACHE_TTL_MS = 20 * 1000;

const normPath = (value) => String(value || '').replace(/\/+$/, '');

const titleFromText = (text) => {
  const cleaned = String(text || '').replace(/\s+/g, ' ').trim();
  if (!cleaned || cleaned.startsWith('# AGENTS.md') || cleaned.startsWith('<')) return '';
  return cleaned.length > 120 ? `${cleaned.slice(0, 117)}...` : cleaned;
};

const pad = (n) => String(n).padStart(2, '0');

const isoLocal = (date = new Date()) => {
  const offset = -date.getTimezoneOffset();
  const sign = offset >= 0 ? '+' : '-';
  const abs = Math.abs(offset);
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`
    + `T${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`
    + `${sign}${pad(Math.floor(abs / 60))}:${pad(abs % 60)}`;
};

const msToIso = (value, fallback = '') => {
  const n = Number(value || 0);
  return n > 0 ? isoLocal(new Date(n)) : fallback;
};

export function resolveCodexHome(explicit) {
  return String(explicit || process.env.CODEX_HOME || join(homedir(), '.codex'));
}

async function readJsonFile(path) {
  try {
    return JSON.parse(await readFile(path, 'utf8'));
  } catch {
    return null;
  }
}

// 对话标题索引：session_index.jsonl 每行一条，顺序即侧栏顺序。
async function readSessionIndex(codexHome) {
  const byId = new Map();
  let raw;
  try {
    raw = await readFile(join(codexHome, 'session_index.jsonl'), 'utf8');
  } catch {
    return byId;
  }
  for (const [index, line] of raw.split(/\r?\n/).entries()) {
    if (!line.trim()) continue;
    try {
      const row = JSON.parse(line);
      const id = String(row.id || '');
      if (!id) continue;
      byId.set(id, { title: titleFromText(row.thread_name), catalogOrder: index });
    } catch { /* 跳过坏行 */ }
  }
  return byId;
}

// 项目清单：local-projects 给数据，project-order / pinned-project-ids 给顺序。
function readProjectState(globalState) {
  const localProjects = globalState?.['local-projects'] || {};
  const pinnedIds = Array.isArray(globalState?.['pinned-project-ids']) ? globalState['pinned-project-ids'] : [];
  const projectOrder = Array.isArray(globalState?.['project-order']) ? globalState['project-order'] : [];
  const orderedIds = [...new Set([...pinnedIds, ...projectOrder])].filter((id) => localProjects[id]);

  const projects = orderedIds.flatMap((projectId, catalogOrder) => {
    const project = localProjects[projectId] || {};
    const rootPaths = Array.isArray(project.rootPaths) ? project.rootPaths.map(normPath).filter(Boolean) : [];
    if (!rootPaths.length) return [];
    const label = String(project.name || basename(rootPaths[0]) || projectId);
    return [{
      projectId,
      projectKind: 'local',
      projectName: label,
      label,
      projectPath: rootPaths[0],
      path: rootPaths[0],
      rootPaths,
      hostId: 'local',
      pinned: pinnedIds.includes(projectId),
      catalogOrder,
    }];
  });

  return {
    projects,
    projectIds: new Set(projects.map((project) => project.projectId)),
    projectOrder: new Map(projects.map((project) => [project.projectId, project.catalogOrder])),
    projectByPath: new Map(projects.flatMap((project) => project.rootPaths.map((path) => [normPath(path), project]))),
    threadAssignments: globalState?.['thread-project-assignments'] || {},
    threadOrders: globalState?.['sidebar-project-thread-orders'] || {},
  };
}

function projectFromCwd(cwd) {
  const path = normPath(cwd);
  const label = basename(path) || path;
  return { projectId: path, projectKind: 'local', projectName: label, label, projectPath: path, path, rootPaths: [path], hostId: 'local' };
}

function assignThreadProject(thread, projectState) {
  const assignment = projectState.threadAssignments?.[thread.id] || {};
  let projectId = String(assignment.projectId || '');
  let project = projectId ? projectState.projects.find((item) => item.projectId === projectId) : null;
  if (!project) {
    const candidates = [assignment.path, assignment.cwd, thread.cwd].map(normPath).filter(Boolean);
    project = candidates.map((path) => projectState.projectByPath.get(path)).find(Boolean) || null;
    projectId = project?.projectId || '';
  }
  if (!project || !projectState.projectIds.has(projectId)) return null;
  const orderedThreadIds = projectState.threadOrders?.[projectId]?.threadIds || [];
  const sidebarOrder = orderedThreadIds.indexOf(thread.id);
  return {
    ...thread,
    projectId,
    projectName: project.label || project.projectName || '',
    projectPath: project.path,
    cwd: project.path,
    projectOrder: projectState.projectOrder.get(projectId) ?? 999999,
    sidebarOrder: sidebarOrder >= 0 ? sidebarOrder : 999999,
  };
}

// threads 表列名在不同 Codex 版本间有增删，按键存在与否挑列，避免整表读不出。
async function readThreadRows(dbPath, diagnostics) {
  if (!existsSync(dbPath)) {
    diagnostics.push({ kind: 'sqlite', path: dbPath, ok: false, reason: 'state_5.sqlite 不存在' });
    return [];
  }
  let DatabaseSync;
  try {
    ({ DatabaseSync } = await import('node:sqlite'));
  } catch (error) {
    diagnostics.push({ kind: 'sqlite', path: dbPath, ok: false, reason: `node:sqlite 不可用：${error?.message || error}` });
    return [];
  }
  let db;
  try {
    db = new DatabaseSync(dbPath, { readOnly: true });
    const columns = new Set(db.prepare('PRAGMA table_info(threads)').all().map((row) => String(row.name)));
    const wanted = ['id', 'cwd', 'title', 'preview', 'created_at_ms', 'updated_at_ms', 'recency_at_ms'];
    const usable = wanted.filter((name) => columns.has(name));
    if (!usable.includes('id') || !usable.includes('cwd')) {
      diagnostics.push({ kind: 'sqlite', path: dbPath, ok: false, reason: 'threads 表缺少 id/cwd 列' });
      return [];
    }
    const orderBy = ['recency_at_ms', 'updated_at_ms', 'id'].filter((name) => columns.has(name)).join(' desc, ');
    const sql = `select ${usable.join(',')} from threads where cwd<>'' and archived=0`
      + (orderBy ? ` order by ${orderBy} desc` : '');
    const rows = db.prepare(sql).all();
    diagnostics.push({ kind: 'sqlite', path: dbPath, ok: true, rows: rows.length, columns: usable });
    return rows;
  } catch (error) {
    diagnostics.push({ kind: 'sqlite', path: dbPath, ok: false, reason: error?.message || String(error) });
    return [];
  } finally {
    try { db?.close(); } catch { /* 只读句柄，关不掉也不影响结果 */ }
  }
}

function buildCatalog({ globalState, sessionIndex, rows }) {
  const projectState = readProjectState(globalState);

  const threads = [];
  for (const [index, row] of rows.entries()) {
    const id = String(row.id || '');
    if (!id) continue;
    const indexed = sessionIndex.get(id);
    const title = titleFromText(row.title) || indexed?.title || titleFromText(row.preview) || id;
    const preview = titleFromText(row.preview) || title;
    const updatedAt = msToIso(row.updated_at_ms ?? row.updated_at, '');
    threads.push({
      id,
      threadId: id,
      hostId: 'local',
      title,
      threadTitle: title,
      preview,
      cwd: String(row.cwd || ''),
      status: 'active',
      createdAt: msToIso(row.created_at_ms ?? row.created_at, updatedAt),
      updatedAt,
      recencyAt: msToIso(row.recency_at_ms, updatedAt),
      catalogOrder: Number(indexed?.catalogOrder ?? index),
    });
  }

  const assigned = threads.map((thread) => assignThreadProject(thread, projectState)).filter(Boolean);

  // 有 local-projects 就按它排；没有就按对话实际 cwd 去重兜底，至少不会空列表。
  const fallbackProjects = new Map();
  for (const thread of threads) {
    const path = normPath(thread.cwd);
    if (path && !fallbackProjects.has(path)) fallbackProjects.set(path, projectFromCwd(path));
  }
  const projects = projectState.projects.length
    ? projectState.projects
    : [...fallbackProjects.values()].sort((a, b) => String(a.label || '').localeCompare(String(b.label || ''), 'zh-Hans-CN'));

  assigned.sort((a, b) => (
    Number(a.projectOrder ?? 999999) - Number(b.projectOrder ?? 999999)
    || Number(a.sidebarOrder ?? 999999) - Number(b.sidebarOrder ?? 999999)
    || Date.parse(b.recencyAt || b.updatedAt || 0) - Date.parse(a.recencyAt || a.updatedAt || 0)
  ));

  return { projects, threads: assigned };
}

let cache = { at: 0, codexHome: '', value: null };

export async function readCodexCatalog({ codexHome = resolveCodexHome(), force = false } = {}) {
  const now = Date.now();
  if (!force && cache.value && cache.codexHome === codexHome && now - cache.at < CACHE_TTL_MS) {
    return cache.value;
  }

  const diagnostics = [];
  const globalState = await readJsonFile(join(codexHome, '.codex-global-state.json'));
  if (globalState) {
    diagnostics.push({
      kind: 'global-state',
      path: join(codexHome, '.codex-global-state.json'),
      ok: true,
      localProjects: Object.keys(globalState['local-projects'] || {}).length,
      assignments: Object.keys(globalState['thread-project-assignments'] || {}).length,
    });
  } else {
    diagnostics.push({ kind: 'global-state', path: join(codexHome, '.codex-global-state.json'), ok: false, reason: '读不到或不是合法 JSON' });
  }

  const sessionIndex = await readSessionIndex(codexHome);
  diagnostics.push({ kind: 'session-index', path: join(codexHome, 'session_index.jsonl'), ok: sessionIndex.size > 0, rows: sessionIndex.size });

  const rows = await readThreadRows(join(codexHome, 'state_5.sqlite'), diagnostics);
  const { projects, threads } = buildCatalog({ globalState, sessionIndex, rows });

  const value = {
    ok: true,
    updatedAt: isoLocal(),
    source: 'Codex local-projects + thread-project-assignments + state_5.sqlite threads',
    projects,
    threads,
    diagnostics: { codexHome, sources: diagnostics },
  };

  cache = { at: now, codexHome, value };
  return value;
}

export function invalidateCodexCatalog() {
  cache = { at: 0, codexHome: '', value: null };
}
