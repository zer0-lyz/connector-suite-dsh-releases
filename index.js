import { join } from 'node:path';
import { readFileSync } from 'node:fs';
import { execFile } from 'node:child_process';
import { resolvePaths } from './setup.js';
import {
  handleConnectorFetch, ROUTE_PREFIX, listenFixedPort, listenFixedPortHttps, ensureLoaded, loadTools,
} from './routes.js';
import { registerStatusTool } from './statusTool.js';
import { registerSetupTools } from './setupTool.js';
import { registerBindTools } from './bindTools.js';
import { registerDocumentTools } from './documentTools.js';
import { handlePaneFetch, PANE_ROUTES } from './paneRoutes.js';
import { registerBundledSkills } from './skillRegistration.js';

export const name = 'connector-suite-dsh';
// Declare every Host service accessed by this plugin; Cordis rejects undeclared access.
// These services must be mounted before the plugin can activate.
export const inject = ['connection', 'workspaceRegistry', 'sessionController', 'skills'];

// 不要导出 Config。cordis 的 resolveConfig 写的是 `if (!runtime.Config) return config;
// const result = runtime.Config["~standard"].validate(config)`，导出空对象会被当成有 schema，
// 然后在取 ["~standard"] 时得到 undefined，抛 "Cannot read properties of undefined (reading 'validate')"。
// 配置项直接从 apply(ctx, config) 的第二个参数读取。

const state = {
  startedAt: new Date().toISOString(),
  dshOrigin: null,
  fixedPort: null,
  fixedPortError: null,
  // Office 加载项只认 https，证书缺失时这里记原因。http 端口照常工作，只影响 Office 侧。
  httpsPort: null,
  httpsPortError: null,
  // 证书缺失文案若不再匹配 setupTool.js 的判定正则，回归标记留在这里（正常情况下恒为 null）。
  httpsCertContractBroken: null,
  lastSetupAt: null,
  lastSetupOk: null,
};

// 独立证书目录，不触碰原版 Office Connector 的证书。
const CERT_DIR = resolvePaths().certDir;
const CERT_SETTINGS_PATH = resolvePaths().certSettingsPath;
const HTTPS_PORT = 40261;
const IS_WINDOWS = process.platform === 'win32';

// ── Windows 上端口占用/权限错误的可读化 ────────────────────────────────
// 40260/40261 落在 Windows 默认动态端口区间附近，容易被 Hyper-V 的动态端口保留区间占住，
// 原始 errno（listen EADDRINUSE: address already in use 127.0.0.1:40261）看不出原因。
// 这里只读系统信息（netsh / netstat / Get-Process），全部失败就不加料，保留原文案。
const runCommand = (cmd, args) => new Promise((resolve) => {
  try {
    execFile(cmd, args, { encoding: 'utf8', windowsHide: true, timeout: 5000 }, (error, stdout) => {
      resolve(error ? '' : String(stdout || ''));
    });
  } catch { resolve(''); }
});

/** 解析 `netsh int ipv4|ipv6 show dynamicport tcp` 的起始端口与数量。 */
export function parseDynamicPort(text) {
  const start = /起始端口\s*:\s*(\d+)/i.exec(text) || /start port\s*:\s*(\d+)/i.exec(text);
  const number = /端口数\s*:\s*(\d+)/i.exec(text) || /number of ports\s*:\s*(\d+)/i.exec(text);
  if (!start || !number) return null;
  const from = Number(start[1]);
  const count = Number(number[1]);
  if (!Number.isInteger(from) || !Number.isInteger(count) || count <= 0) return null;
  return { from, count, to: from + count - 1 };
}

/**
 * 解析 `netsh int ipv4|ipv6 show excludedportrange tcp`：Hyper-V/WSL 实际是往这里写保留区间，
 * 被保留的端口 listen 时同样报 EADDRINUSE。返回所有 [起, 止] 区间。
 */
export function parseExcludedRanges(text) {
  const ranges = [];
  for (const line of String(text || '').split(/\r?\n/)) {
    // 形如 "  40260        40300     *    "（起始端口 结束端口 *），表头/分隔线不含两个数字列。
    const match = /^\s*(\d{1,5})\s+(\d{1,5})\s+\S/.exec(line);
    if (!match) continue;
    const from = Number(match[1]);
    const to = Number(match[2]);
    if (Number.isInteger(from) && Number.isInteger(to) && from > 0 && to >= from && to <= 65535) ranges.push({ from, to });
  }
  return ranges;
}

/** 端口是否落在 Windows 动态端口保留区间内；落在就返回区间，否则 null。 */
async function findReservedPortRange(port) {
  const [v4, v6, ex4, ex6] = await Promise.all([
    runCommand('netsh.exe', ['int', 'ipv4', 'show', 'dynamicport', 'tcp']),
    runCommand('netsh.exe', ['int', 'ipv6', 'show', 'dynamicport', 'tcp']),
    runCommand('netsh.exe', ['int', 'ipv4', 'show', 'excludedportrange', 'tcp']),
    runCommand('netsh.exe', ['int', 'ipv6', 'show', 'excludedportrange', 'tcp']),
  ]);
  for (const text of [v4, v6]) {
    const range = parseDynamicPort(text);
    if (range && port >= range.from && port <= range.to) return { ...range, kind: 'dynamicport' };
  }
  for (const text of [ex4, ex6]) {
    const hit = parseExcludedRanges(text).find((r) => port >= r.from && port <= r.to);
    if (hit) return { from: hit.from, to: hit.to, count: hit.to - hit.from + 1, kind: 'excludedportrange' };
  }
  return null;
}

/** netstat -ano 里找占着该端口的 PID，再换成进程名；查不到返回空串。 */
async function findPortOwner(port) {
  const text = await runCommand('netstat.exe', ['-ano']);
  if (!text) return '';
  const pids = new Set();
  for (const line of text.split(/\r?\n/)) {
    // 只看 LISTENING 行；地址列可能是 127.0.0.1:40261 或 [::1]:40261。
    if (!/LISTENING/i.test(line)) continue;
    const match = /[:.\]]\s*(\d+)\s+\S+\s+LISTENING\s+(\d+)/i.exec(line);
    if (match && Number(match[1]) === port) pids.add(match[2]);
  }
  if (!pids.size) return '';
  const out = [];
  for (const pid of [...pids].slice(0, 5)) {
    // Get-Process 只给进程名和 PID，不带路径、命令行等可能含敏感信息的内容。
    const info = await runCommand('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', `(Get-Process -Id ${pid} -ErrorAction SilentlyContinue).ProcessName`]);
    const name = info.trim();
    out.push(name ? `${name} (PID ${pid})` : `PID ${pid}`);
  }
  return out.join('、');
}

/**
 * 把监听失败的原始错误翻译成人能看懂的原因。只在 Windows 上加料；
 * macOS 上原样返回，不改变现有文案。
 */
export async function describeListenError(error, port) {
  const message = String(error?.message || error);
  if (!IS_WINDOWS) return message;
  const code = error?.code;
  if (code === 'EADDRINUSE') {
    const range = await findReservedPortRange(port);
    if (range) {
      const what = range.kind === 'excludedportrange'
        ? `端口 ${port} 落在 Windows 端口排除区间（${range.from}–${range.to}，共 ${range.count} 个），被系统预留（常见原因：Hyper-V / WSL / WinNAT 动态保留）。`
        : `端口 ${port} 落在 Windows 动态端口保留区间（${range.from}–${range.to}，起始 ${range.from}、数量 ${range.count}），被系统预留（例如 Hyper-V）。`;
      return `${message}｜${what}`
        + '解决办法：以管理员身份运行 `netsh int ipv4 set dynamicport tcp start=49152 number=16384`（IPv6 同理），'
        + `或用 \`netsh int ipv4 add excludedportrange protocol=tcp startport=${port} numberofports=1\` 排除该端口后重启 DSH。`;
    }
    const owner = await findPortOwner(port);
    if (owner) return `${message}｜端口 ${port} 已被本机进程占用：${owner}`;
    return message;
  }
  if (code === 'EACCES' || code === 'EPERM') {
    return `${message}｜权限不足：当前进程无权监听端口 ${port}，请以管理员身份运行，或检查本机安全软件/防火墙是否拦截。`;
  }
  return message;
}

/**
 * Windows 上证书物料只有 PFX：从 certificate-settings.json 读 pfxPath + pfxPassphrase。
 * 读不到（settings 不存在、PFX 不存在）时抛出文案里带「证书」「缺失」的 Error，
 * 这样 setupTool.js 的 /ENOENT|no such file|证书.*缺失/i 仍能判定为"证书尚未生成，需重启"。
 * 只在 Windows 分支调用；macOS 继续用 localhost.pem / localhost-key.pem。
 */
export function loadWindowsTlsMaterial(settingsPath = CERT_SETTINGS_PATH) {
  // 打个标记，失败路径据此决定要不要跑"证书缺失文案"断言，避免把端口占用之类的错误误判成证书问题。
  const fail = (message, cause) => Object.assign(new Error(message), { certMissing: true, cause });
  let settings;
  try {
    settings = JSON.parse(readFileSync(settingsPath, 'utf8'));
  } catch (error) {
    throw fail(`证书配置缺失：无法读取 ${settingsPath}（${error?.code || error?.message || error}）`, error);
  }
  const pfxPath = settings?.pfxPath;
  if (!pfxPath || typeof pfxPath !== 'string') {
    throw fail(`证书配置缺失：${settingsPath} 里没有 pfxPath`);
  }
  let pfx;
  try {
    pfx = readFileSync(pfxPath);
  } catch (error) {
    // 只带 pfxPath 和错误码，不带口令等任何物料内容。
    throw fail(`证书缺失：无法读取 ${pfxPath}（${error?.code || error?.message || error}）`, error);
  }
  const passphrase = typeof settings?.pfxPassphrase === 'string' ? settings.pfxPassphrase : '';
  return { pfx, passphrase };
}

/**
 * setupTool.js:46,48 用 /ENOENT|no such file|证书.*缺失/i 判断"证书还没生成、配置完重启即可"。
 * Windows 换成 PFX 之后，失败文案必须继续命中这个正则，否则一键配置会被拒。
 * 导出出来给验证脚本断言用。
 */
export const CERT_MISSING_PATTERN = /ENOENT|no such file|证书.*缺失/i;
export function assertCertMissingMessage(message) {
  if (!CERT_MISSING_PATTERN.test(String(message || ''))) {
    throw new Error(`证书缺失文案不再匹配 setupTool 的判定正则：${String(message).slice(0, 200)}`);
  }
  return true;
}

// ── HTTPS 监听的可重入运行时 ──────────────────────────────────────────
// 证书物料可能在插件启动之后才由「一键配置」生成。启动时那次失败不能变成终身失败：
// 监听做成可重入的，配置成功后由 setupTool / paneRoutes 调 state.retryHttps() 在进程内重起，
// 用户不必重启插件或 DSH。
const httpsRuntime = { close: null, disposed: false, pending: null };

/**
 * 起（或重起）40261 的 HTTPS 监听。永不抛：失败原因写进 state.httpsPortError，httpsPort 保持 null。
 * - 已在监听：直接返回 { ok: true, alreadyRunning: true }；
 * - 正在起：复用同一个 Promise，避免并发两次 listen 把端口占住；
 * - 已释放（effect 清理后）：不起监听。
 */
export function startHttpsListener(ctx, paneHandler) {
  if (httpsRuntime.disposed) return Promise.resolve({ ok: false, reason: 'disposed' });
  if (state.httpsPort === HTTPS_PORT && !state.httpsPortError && httpsRuntime.close) {
    return Promise.resolve({ ok: true, alreadyRunning: true });
  }
  if (httpsRuntime.pending) return httpsRuntime.pending;

  // 失败路径只有一条：记原因、保持 httpsPort 为 null。
  // 证书没配好不等于"没起来"：让 httpsPort 变成 40261 会让 checkOfficeRegistrationTarget 误判就绪。
  const handleFailure = async (error) => {
    const message = await describeListenError(error, HTTPS_PORT);
    state.httpsPortError = message;
    state.httpsPort = null;
    // 显式断言：证书物料读不到时，文案必须仍然匹配 setupTool.js 的 /ENOENT|no such file|证书.*缺失/i。
    // 不满足就是回归。断言在这里报出来而不是让 effect 抛出未处理拒绝——插件不能把 DSH 拖崩，
    // 但回归必须是响的：error 级日志 + 状态里留标记。
    if (error?.certMissing) {
      try { assertCertMissingMessage(message); } catch (assertion) {
        state.httpsCertContractBroken = String(assertion?.message || assertion);
        ctx.logger?.error?.(`connector-suite: 证书缺失文案回归 —— ${state.httpsCertContractBroken}`);
      }
    }
    ctx.logger?.warn?.(`connector-suite: https 端口 ${HTTPS_PORT} 未启用（${state.httpsPortError}），Office 加载项无法加载，WPS 侧不受影响`);
    return { ok: false, reason: message, certMissing: error?.certMissing === true };
  };

  const run = (async () => {
    let started;
    try {
      // Windows 只用 PFX 物料（不从 PFX 导 PEM）；macOS 分支用那对 PEM。
      const tlsOptions = IS_WINDOWS
        ? (() => { const { pfx, passphrase } = loadWindowsTlsMaterial(); return { pfx, passphrase }; })()
        : { certPath: join(CERT_DIR, 'localhost.pem'), keyPath: join(CERT_DIR, 'localhost-key.pem') };
      started = await listenFixedPortHttps(HTTPS_PORT, { ...tlsOptions, paneHandler, dshContext: ctx });
    } catch (error) {
      // 证书物料读不到是同步抛的；走同一条失败路径，httpsPort 保持 null。
      return handleFailure(error);
    }
    if (httpsRuntime.disposed) {
      try { await started(); } catch {}
      return { ok: false, reason: 'disposed' };
    }
    httpsRuntime.close = started;
    state.httpsPort = HTTPS_PORT;
    state.httpsPortError = null;
    state.httpsCertContractBroken = null;
    // 监听真的起来了，就不再需要用户重启。
    state.httpsRestartRequired = false;
    // ::1 起不来不算失败：manifest 写死 localhost，但只要 127.0.0.1 通，多数解析顺序下都连得上。
    if (started.loopbackNote) ctx.logger?.warn?.(`connector-suite: https 回环 ${started.loopbackNote}，localhost 若解析到 ::1 将连不上`);
    ctx.logger?.info?.(`connector-suite: https 端口 ${HTTPS_PORT} 已就绪`);
    return { ok: true };
  })();

  httpsRuntime.pending = run;
  const clear = () => { if (httpsRuntime.pending === run) httpsRuntime.pending = null; };
  run.then(clear, clear);
  return run;
}

// DSH 端口上只登记静态路径。带会话号或命令号的接口（如 /api/sessions/{id}/heartbeat）
// 在 DSH 的 connection.fetch 里没法用占位符登记，这些走固定端口，加载项本来就走那边。
// 需要从 DSH 端口访问任意接口时，用 /api/connector/call 转发。
const DSH_ROUTES = [
  ['health', ['GET']],
  ['handshake', ['GET']],
  ['ping', ['GET']],
  ['echo', ['POST']],
  ['tools/schema', ['GET']],
  ['debug/commands', ['GET']],
  ['clipboard', ['GET', 'POST']],
  ['sessions', ['GET']],
  ['sessions/register', ['POST']],
  ['deepseek/sessions', ['POST']],
  ['deepseek/tool', ['POST']],
  ['call', ['POST']],
  // Office 加载项的"检查更新"面板。走 DSH 端口时也要有，否则面板会 404。
  ['update/check', ['GET']],
  ['update/apply', ['POST']],
  // 侧边栏面板用的接口：面板和接口同源，不需要加载项那套握手标识。
  ...PANE_ROUTES,
];

// 路由层准入：返回的函数给出 数字状态码 = 拒绝，null/undefined = 放行。
//
// - DSH <= 0.2：宿主提供 connection.requestRejection（源策略判定），必须以
//   connection 为 this 调用。
// - DSH >= 0.3：Connection 移除了 requestRejection / ConnectionAdmission /
//   admitConnection。经 connection.fetch.register 登记的精确路由，由
//   Connection.createSharedFetchHandler 先确认 peer.principal.kind === 'owner'
//   才交给 route.fetch；外层 webserver 还先做过 isTrustedRequest（Host/Origin）
//   校验。请求能走到这里，说明宿主已经完成 源策略 + 凭据验证 + owner 校验，
//   这里**不能**再调宿主的 connection.admit 重复准入：token 认证会二次触发
//   设备绑定（deviceHub.bindLogin 可能同步关闭 Peer），并把每次请求的
//   AbortSignal 登记进登录 Peer 的持有列表，副作用导致"宿主已放行的请求被
//   插件第二遍拒掉"（面板报 rejected by host）。
//
// 所以 0.3+ 只做无副作用、纯头部的源策略围栏（sourceFence），且刻意是宿主
// 围栏的严格子集：host 头必须存在、拒绝 sec-fetch-site: cross-site、带 origin
// 时必须是 http(s) 且与 host 同 authority。不检查 loopback / trustedHosts：
// 那是宿主的部署策略（bind 地址、远程受信主机），插件没有这个配置；严格子集
// 保证任何被宿主放行的请求都不会被这里误拒，而宿主将来若放宽源策略，这里
// 仍挡住跨站。登录身份与 owner 校验由宿主完成，插件不重复验证凭据。
export function resolveHostAdmission(ctx) {
  const connection = ctx?.connection;
  if (!connection) return null;
  if (typeof connection.requestRejection === 'function') {
    return (request) => connection.requestRejection(request);
  }
  // 0.3+：只有登记在 connection.fetch 上的路由，才是宿主鉴权过的路径。
  if (connection.fetch && typeof connection.fetch.register === 'function') {
    return sourceFence;
  }
  return null;
}

function headerValue(headers, name) {
  if (headers instanceof Headers) return headers.get(name) ?? undefined;
  const value = headers?.[name];
  return typeof value === 'string' ? value : undefined;
}

function parseAuthority(authority, scheme = 'http:') {
  try {
    return new URL(`${scheme}//${authority}`);
  } catch {
    return undefined;
  }
}

function isSameAuthorityOrigin(origin, host) {
  let originUrl;
  try {
    originUrl = new URL(origin);
  } catch {
    return false;
  }
  const scheme = originUrl.protocol === 'https:' ? 'https:'
    : originUrl.protocol === 'http:' ? 'http:'
      : undefined;
  if (scheme === undefined) return false;
  const hostUrl = parseAuthority(host, scheme);
  return hostUrl !== undefined && originUrl.host === hostUrl.host;
}

export function sourceFence(request) {
  const host = headerValue(request?.headers, 'host');
  if (host === undefined) return 403;
  if (headerValue(request.headers, 'sec-fetch-site') === 'cross-site') return 403;
  const origin = headerValue(request.headers, 'origin');
  if (origin === undefined) return null;
  return isSameAuthorityOrigin(origin, host) ? null : 403;
}


export function apply(ctx, config = {}) {
  const fixedPort = Number(config.fixedPort ?? 40260);

  ctx.effect(() => registerBundledSkills(ctx), 'connector-suite: bundled skills');

  // 固定端口只供加载项协议使用，不暴露面板操作。
  const paneHandler = async () => {
    // 面板包含绑定和配置写操作，不接受固定端口的跨源访问；仅 DSH 同源路由可访问。
    return new Response(JSON.stringify({ ok: false, error: { code: 'FORBIDDEN', message: '面板接口仅可通过 DSH 同源访问' } }), {
      status: 403, headers: { 'content-type': 'application/json; charset=utf-8' },
    });
  };

  // 1. 在 DSH 自己的端口上登记接口
  ctx.effect(() => {
    const reg = ctx.connection && ctx.connection.fetch;
    if (!reg || typeof reg.register !== 'function') {
      ctx.logger?.warn?.('connector-suite: connection.fetch 不可用，DSH 路由未注册');
      return () => {};
    }
    const disposers = [];
    for (const [name, methods] of DSH_ROUTES) {
      const path = `${ROUTE_PREFIX}/${name}`;
      const isPane = name.startsWith('pane/');
      // GET/HEAD 必须用 buffered，不能用 streaming。
      // DSH 的 http-bridge 在 streaming 模式下会给每个请求都挂上 body 流
      // （Readable.toWeb(req)），而 WHATWG Request 禁止 GET/HEAD 带 body，
      // 构造时直接抛 "Request with GET/HEAD method cannot have body"。
      // 这个抛出发生在 DSH 的 bridge 里，被 webserver 的兜底接住 → 返回空的 400。
      // buffered 模式下 bridge 先把 body 读完再构造 Request，GET 无 body 就不挂 body。
      const needsStream = methods.some((method) => method !== 'GET' && method !== 'HEAD');
      try {
        const off = reg.register({
          path,
          methods,
          requestBody: needsStream ? 'streaming' : 'buffered',
          fetch: async (request) => {
            // 源策略围栏（无副作用）；凭据与 owner 校验已由宿主在路由分发前完成。
            // 见上方 sourceFence 注释：这里不再重复跑宿主完整 admission。
            const admit = resolveHostAdmission(ctx);
            const origin = typeof request.url === 'string' ? new URL(request.url).origin : null;
            state.dshOrigin = origin;
            try {
              // 面板接口自己处理，不走加载项那套标识检查。
              return isPane
                ? await handlePaneFetch(request, {
                  admit,
                  state,
                  dshContext: ctx,
                  config: { officeBaseUrl: config.officeBaseUrl, wpsAddinUrl: config.wpsAddinUrl },
                })
                : await handleConnectorFetch(request, { admit, origin, dshContext: ctx });
            } catch (error) {
              ctx.logger?.error?.(`connector-suite: ${error?.message || error}`);
              return new Response(JSON.stringify({ ok: false, error: { code: 'INTERNAL', message: String(error?.message || error) } }), {
                status: 500, headers: { 'content-type': 'application/json; charset=utf-8' },
              });
            }
          },
        });
        disposers.push(off);
      } catch (error) {
        ctx.logger?.warn?.(`connector-suite: 路由登记失败 ${path}：${error?.message || error}`);
      }
    }
    return async () => { for (const off of disposers) { try { await off(); } catch {} } };
  }, 'connector-suite: dsh routes');

  // 2. 占用固定端口，给加载项一个稳定地址
  ctx.effect(() => {
    let close;
    let disposed = false;
    listenFixedPort(fixedPort, '127.0.0.1', paneHandler, ctx).then((fn) => {
      if (disposed) return fn();
      close = fn;
      state.fixedPort = fixedPort;
      state.fixedPortError = null;
      ctx.logger?.info?.(`connector-suite: 固定端口 ${fixedPort} 已就绪`);
    }).catch(async (error) => {
      state.fixedPortError = await describeListenError(error, fixedPort);
      ctx.logger?.warn?.(`connector-suite: 固定端口 ${fixedPort} 无法使用（${state.fixedPortError}），加载项将只能通过 DSH 端口访问`);
    });
    return () => { disposed = true; return close?.(); };
  }, 'connector-suite: fixed port');

  // 3. 再开一条 https：Office 的 manifest 里写死了 https://localhost:40261，不给 tls 就加载不出任务窗格。
  //    证书读不到不崩——WPS 侧走 http 仍然可用，只把原因记进 state.httpsPortError 让人能查。
  //    证书物料可能在插件启动之后才由「一键配置」生成，所以监听做成可重入的：
  //    启动时试一次，之后每次配置成功都能在进程内重试（state.retryHttps），不必重启插件或 DSH。
  ctx.effect(() => {
    httpsRuntime.disposed = false;
    state.retryHttps = () => startHttpsListener(ctx, paneHandler);
    startHttpsListener(ctx, paneHandler);
    return () => {
      httpsRuntime.disposed = true;
      const close = httpsRuntime.close;
      httpsRuntime.close = null;
      return close?.();
    };
  }, 'connector-suite: https port');

  // 4. 状态查询工具
  ctx.effect(() => registerStatusTool(ctx, state), 'connector-suite: status tool');

  // 5. 配置工具：检查配置状态、执行一键配置
  ctx.effect(() => registerSetupTools(ctx, state, {
    officeBaseUrl: config.officeBaseUrl,
    wpsAddinUrl: config.wpsAddinUrl,
  }), 'connector-suite: setup tools');

  // 6. 对话侧绑定：列出打开的文档、绑定到当前对话、解除绑定。
  //    用户不用再回 WPS/Office 面板点"保存项目绑定"。
  ctx.effect(() => registerBindTools(ctx, state), 'connector-suite: bind tools');

  // 7. 文档读写工具：绑定后直接读写 WPS 表格/文字。
  //    登记要读工具清单，所以是异步的；失败只记日志，不影响其它部分。
  ctx.effect(() => {
    let dispose = () => {};
    let disposed = false;
    registerDocumentTools(ctx, state, { registerLegacyAliases: config.registerLegacyAliases }).then((off) => {
      if (disposed) return off();
      dispose = off;
    }).catch((error) => {
      ctx.logger?.warn?.(`connector-suite: 文档工具登记失败：${error?.message || error}`);
    });
    return () => { disposed = true; return dispose(); };
  }, 'connector-suite: document tools');

  // 8. 启动时读磁盘上的绑定和对话状态，并预热工具清单
  ctx.effect(() => {
    ensureLoaded().then(
      () => ctx.logger?.info?.('connector-suite: 绑定数据已载入'),
      (error) => ctx.logger?.warn?.(`connector-suite: 绑定数据载入失败：${error?.message || error}`),
    );
    loadTools().then(
      (tools) => ctx.logger?.info?.(`connector-suite: 工具清单 ${tools.length} 条`),
      () => {},
    );
    return () => {};
  }, 'connector-suite: preload');
}
