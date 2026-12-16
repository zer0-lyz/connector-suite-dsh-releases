// 侧边栏面板用的接口。
//
// 面板跑在 DSH 页面里，和接口同源，所以不需要加载项那套「先握手拿标识」的流程；
// 安全边界由两层组成：宿主在路由分发前完成源策略 + 凭据验证 + owner 校验；
// 插件层只做无副作用的源策略围栏（见 index.js sourceFence），不重复跑宿主 admission。
//
// 面板列出打开着的文档、把文档绑定到当前对话、解除绑定。对话号由面板随请求提交，
// 项目归属由 DSH 目录核对；安全边界（跨站围栏 + 宿主 owner 校验）见 index.js sourceFence。
import { listDocuments, bindDocument, unbindDocument, listThreadBindings } from './bindTools.js';
import { readDeepseekCatalog, resolveThreadIdentity } from './deepseekCatalog.js';
import { inspectSetup, runSetup, trustRootCert } from './setup.js';
import { loadManifestText, checkWpsRegistrationTarget, checkOfficeRegistrationTarget } from './setupTool.js';
// 版本号只有一个来源：routes.js 从 package.json 读出来的 PRODUCT_VERSION。
// 面板显示的和加载项「检查更新」看到的是同一个值，改版本号不用改两处。
import { PRODUCT_VERSION } from './routes.js';

const json = (status, body) => new Response(JSON.stringify(body), {
  status,
  headers: { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' },
});

// 宿主准入的状态码 → 错误码。503 表示宿主的安全检查本身没跑成（不可用或抛错），
// 和"你就是没权限"要分开说，否则用户会去查权限，而问题其实在宿主检查。
export function hostRejectionCode(status) {
  if (status === 401) return 'UNAUTHORIZED';
  if (status === 503) return 'HOST_AUTH_UNAVAILABLE';
  return 'FORBIDDEN';
}

const fail = (status, code, message, details = {}) => json(status, {
  ok: false,
  error: { code, message, details },
});

/** 面板要登记到 DSH 端口上的精确路径（不含前缀）。 */
export const PANE_ROUTES = [
  ['pane/status', ['GET']],
  ['pane/documents', ['POST']],
  ['pane/bindings', ['POST']],
  ['pane/bind', ['POST']],
  ['pane/unbind', ['POST']],
  // 一键配置：检查只读、执行会写本机文件，所以分成两条。
  ['pane/setup/check', ['GET']],
  ['pane/setup/run', ['POST']],
  // 信任根证书：会写当前用户证书存储，必须由用户核验指纹后明确确认，所以单独一条。
  ['pane/setup/trust', ['POST']],
  ['pane/wps-setup/check', ['GET']],
  ['pane/wps-setup/run', ['POST']],
];

/** 把配置状态整理成面板直接能画的结构。 */
function summarizeSetup(status) {
  const cert = status.certificate || {};
  const certState = cert.state || 'missing';
  // 证书只要不是 ready 就算没到位；untrusted 的意思是证书在但系统不认，
  // 面板要提示的是"还差一步信任"，不是"证书坏了"。
  const officeInstalled = status.office.filter((x) => x.installed).length;
  const officeTotal = status.office.length;
  return {
    ready: certState === 'ready' && officeInstalled === officeTotal && Boolean(status.wps.registered),
    certificate: {
      state: certState,
      reason: cert.reason || null,
      ok: certState === 'ready',
      // untrusted 单独标出来：证书在但系统不信任，面板要给出核验指纹并确认信任的入口
      needsTrust: certState === 'untrusted',
      // 根证书 SHA-1 指纹：面板原样显示给用户核验，用户确认后原样回传，
      // 证书脚本再与 certificate-settings.json 里记录的值比对一致才写根存储。
      // 没有指纹就不给「信任根证书」按钮——无法核验的信任动作不该被一键点掉。
      rootThumbprint: cert.rootThumbprint ?? null,
    },
    office: { installed: officeInstalled, total: officeTotal, ok: officeInstalled === officeTotal },
    // registered 是「WPS 认不认这条注册」，loaded 是「WPS 这次启动有没有真的把它加载起来」。
    // 注册了但没加载，多半是改了注册表还没重启 WPS，两件事要分开说。
    wps: {
      registered: Boolean(status.wps.registered),
      ok: Boolean(status.wps.registered),
      loaded: status.wps.loaded || { wps: false, et: false },
      // 「注册成立」和「这次启动真的加载了」是两件事，面板要能分开说：
      // 后者不成立时给的是「重启 WPS」这一步，而不是笼统一句「已注册」。
      needsRestart: Boolean(status.wps.registered) && !(status.wps.loaded?.et && status.wps.loaded?.wps),
    },
  };
}

async function readJson(request) {
  try { return await request.json(); } catch { return {}; }
}

/**
 * 配置写完之后在进程内重试 HTTPS 监听。
 * 证书物料可能在插件启动之后才生成；不重试的话用户必须重启插件或 DSH 才能让 40261 起来。
 * state.retryHttps 由 index.js 的 effect 挂上；测试里没有就跳过。
 */
async function retryHttpsAfterSetup(state) {
  if (typeof state?.retryHttps !== 'function') return null;
  try { return await state.retryHttps(); } catch (error) { return { ok: false, reason: String(error?.message || error) }; }
}

// bindTools 抛的是带 code 的普通对象，没有 status。面板要给出正确的 HTTP 状态码，
// 所以在这里把已知的业务错误码映射过去；没列到的按 500。
const STATUS_BY_CODE = {
  NO_THREAD: 400,
  SESSION_NOT_ONLINE: 404,
  NO_DOCUMENT_OPEN: 409,
  AMBIGUOUS_DOCUMENT: 409,
  SESSION_NOT_BOUND: 409,
  DOCUMENT_BINDING_OCCUPIED: 409,
  DOCUMENT_IDENTITY_REQUIRED: 409,
};

function statusOf(error) {
  if (error?.status) return error.status;
  return STATUS_BY_CODE[error?.code] || 500;
}

/** 面板请求里的对话号经 DSH 目录确认了项目归属后，就按该对话的身份执行绑定。 */
function paneIdentity(resolved) {
  return { threadId: resolved.threadId, threadTitle: resolved.threadTitle, projectId: resolved.projectId, projectName: resolved.projectName, projectPath: resolved.projectPath };
}

/** 状态里没有线程号就说明面板没挂在任何对话上，绑定无从谈起。 */
function requireThreadId(body) {
  const threadId = String(body?.threadId || '').trim();
  if (!threadId) {
    throw {
      code: 'NO_THREAD',
      status: 400,
      message: '当前没有打开的对话。请先打开或新建一个对话，再绑定文档。',
      details: {},
    };
  }
  return threadId;
}

/**
 * 处理面板请求。
 * @param request 标准 Request
 * @param opts.admit  源策略围栏（index.js sourceFence），已统一成「数字状态码 = 拒绝，null/undefined = 放行」
 * @param opts.state  插件运行状态，用来回报固定端口等信息
 * @param opts.config 插件配置：officeBaseUrl / wpsAddinUrl
 * @param opts.setup  覆盖配置读写实现（测试用）：{ inspectSetup, runSetup, loadManifestText }
 */
export async function handlePaneFetch(request, { admit, state = {}, config = {}, setup = null, dshContext = null } = {}) {
  const url = new URL(request.url || '/', 'http://127.0.0.1');
  const path = url.pathname.replace(/^\/api\/connector/, '');
  const method = (request.method || 'GET').toUpperCase();

  if (admit) {
    const rejection = admit({
      method,
      url: url.pathname + url.search,
      headers: Object.fromEntries(request.headers),
      signal: request.signal,
    });
    if (rejection !== undefined && rejection !== null) {
      return fail(rejection, hostRejectionCode(rejection), `rejected by host (${rejection})`);
    }
  }

  try {
    // 配置读写默认走真实实现；测试时传 setup 进来顶替，避免真的写本机文件。
    const inspect = setup?.inspectSetup || inspectSetup;
    const run = setup?.runSetup || runSetup;
    const loadManifest = setup?.loadManifestText || loadManifestText;
    const trust = setup?.trustRootCert || trustRootCert;

    if (path === '/pane/status' && method === 'GET') {
      // 端口是插件自己开的，监听结果由 index.js 写在 state 里；这里只读不探测，
      // 否则每刷一次面板就要对两个端口各发一次请求。字段名沿用 bridges，
      // 面板画绿点/红点那段代码不用改。
      const httpPort = state.fixedPort ?? null;
      const httpsPort = state.httpsPort ?? null;
      const bridges = [
        {
          id: 'wps',
          label: 'WPS',
          url: httpPort ? `http://127.0.0.1:${httpPort}` : '',
          // 端口没开起来、或开的时候报过错，都算不可达。
          reachable: Boolean(httpPort) && !state.fixedPortError,
          error: state.fixedPortError ?? null,
        },
        {
          id: 'office',
          label: 'Office',
          url: httpsPort ? `https://localhost:${httpsPort}` : '',
          reachable: Boolean(httpsPort) && !state.httpsPortError,
          error: state.httpsPortError ?? null,
        },
      ];
      return json(200, {
        ok: true,
        plugin: 'connector-suite-dsh',
        version: PRODUCT_VERSION,
        startedAt: state.startedAt ?? null,
        fixedPort: httpPort,
        fixedPortError: state.fixedPortError ?? null,
        httpsPort,
        httpsPortError: state.httpsPortError ?? null,
        documentToolCount: state.documentToolCount ?? 0,
        lastBindAt: state.lastBindAt ?? null,
        lastBindDocument: state.lastBindDocument ?? null,
        bridges,
      });
    }

    if (path === '/pane/documents' && method === 'POST') {
      const threadId = requireThreadId(await readJson(request));
      // 目录仅核对声明的对话与项目关系，不证明请求来自该对话。
      const resolved = await resolveThreadIdentity(dshContext, threadId, request.signal);
      // 对话标题从 DSH 目录补，用来显示"被哪个对话绑定"；目录读不到时只显示对话号。
      const catalog = await readDeepseekCatalog(dshContext, request.signal).catch(() => null);
      const result = await listDocuments({ threadId, identity: paneIdentity(resolved), claimedProjectId: resolved.projectId, catalog });
      return json(200, { ...result, identity: { ...resolved, source: 'pane-request+catalog', trusted: true } });
    }

    if (path === '/pane/bindings' && method === 'POST') {
      const threadId = requireThreadId(await readJson(request));
      const resolved = await resolveThreadIdentity(dshContext, threadId, request.signal);
      // 对话标题从 DSH 目录补；目录读不到时照样返回绑定，只是对话名显示为对话号。
      const catalog = await readDeepseekCatalog(dshContext, request.signal).catch(() => null);
      const result = await listThreadBindings({ threadId, identity: paneIdentity(resolved), catalog });
      return json(200, result);
    }

    if (path === '/pane/bind' && method === 'POST') {
      const body = await readJson(request);
      const threadId = requireThreadId(body);
      const resolved = await resolveThreadIdentity(dshContext, threadId, request.signal);
      const result = await bindDocument({
        threadId,
        sessionId: body?.sessionId ? String(body.sessionId) : undefined,
        threadTitle: resolved.threadTitle,
        identity: paneIdentity(resolved),
        // 面板上点了"改绑到当前对话"才允许接管别的对话的绑定。
        takeOver: body?.takeOver === true,
      });
      state.lastBindAt = result.boundAt;
      state.lastBindDocument = result.documentName;
      return json(200, result);
    }

    if (path === '/pane/unbind' && method === 'POST') {
      const body = await readJson(request);
      const threadId = requireThreadId(body);
      const resolved = await resolveThreadIdentity(dshContext, threadId, request.signal);
      // 给了 sessionId 就只解这一个文档；不给才全解（面板上的"全部解绑"按钮）。
      return json(200, await unbindDocument({
        threadId,
        sessionId: body?.sessionId ? String(body.sessionId) : undefined,
        // 总览里解绑已经关闭的文档：没有会话号，按文档身份删当前对话的记录。
        documentKey: !body?.sessionId && body?.documentKey ? String(body.documentKey) : undefined,
        identity: paneIdentity(resolved),
        // 面板上点了"解除占用"才允许删掉别的对话的绑定。
        releaseOccupied: body?.releaseOccupied === true,
      }));
    }

    // WPS 专用配置不读取或修改 Office/证书，也不要求 Office 清单存在。
    if (path === '/pane/wps-setup/check' && method === 'GET') {
      const status = await inspect({ scope: 'wps', wpsAddinUrl: config.wpsAddinUrl });
      return json(200, {
        ok: true,
        ready: Boolean(status.wps?.registered),
        wps: {
          registered: Boolean(status.wps?.registered),
          ok: Boolean(status.wps?.registered),
          loaded: status.wps?.loaded || { wps: false, et: false },
        },
      });
    }
    if (path === '/pane/wps-setup/run' && method === 'POST') {
      const body = await readJson(request);
      const target = checkWpsRegistrationTarget(state, config.wpsAddinUrl);
      if (body?.dryRun !== true && !target.ok) return fail(409, target.code, target.message);
      const result = await run({ scope: 'wps', wpsAddinUrl: config.wpsAddinUrl, dryRun: body?.dryRun === true });
      if (!target.ok) result.wpsTargetWarning = target;
      state.lastSetupAt = new Date().toISOString();
      state.lastSetupOk = result.ok;
      const status = await inspect({ scope: 'wps', wpsAddinUrl: config.wpsAddinUrl });
      return json(200, { ...result, summary: { ready: Boolean(status.wps?.registered) } });
    }

    // 只读：当前配置到位情况。面板每次刷新都会调，所以不做任何写入。
    if (path === '/pane/setup/check' && method === 'GET') {
      const status = await inspect({ wpsAddinUrl: config.wpsAddinUrl, officeBaseUrl: config.officeBaseUrl, manifestText: await loadManifest() });
      const summary = summarizeSetup(status);
      const wpsTarget = checkWpsRegistrationTarget(state, config.wpsAddinUrl);
      const officeTarget = checkOfficeRegistrationTarget(state, config.officeBaseUrl);
      return json(200, { ok: true, ...summary, ready: summary.ready && wpsTarget.ok && officeTarget.ready === true, wpsTarget, officeTarget });
    }

    // 执行一键配置。dryRun 只预览不写，面板先跑一次预览给用户看再确认。
    if (path === '/pane/setup/run' && method === 'POST') {
      const body = await readJson(request);
      const target = checkWpsRegistrationTarget(state, config.wpsAddinUrl);
      const officeTarget = checkOfficeRegistrationTarget(state, config.officeBaseUrl);
      if (body?.dryRun !== true && !target.ok) return fail(409, target.code, target.message);
      if (body?.dryRun !== true && !officeTarget.ok) return fail(409, officeTarget.code, officeTarget.message);
      const manifestText = await loadManifest();
      if (!manifestText) {
        return fail(500, 'MANIFEST_MISSING', '插件目录里找不到 assets/office/manifest.xml，无法写入 Office 加载项清单');
      }
      const result = await run({
        officeBaseUrl: config.officeBaseUrl,
        wpsAddinUrl: config.wpsAddinUrl,
        manifestText,
        dryRun: body?.dryRun === true,
      });
      if (body?.dryRun !== true) {
        if (result.steps?.some((s) => s.step === '证书' && s.changed)) state.httpsRestartRequired = true;
        // 先重试监听，再算 officeTarget：证书刚生成时 40261 能在这一轮就起来，
        // 面板拿到的就是「已就绪」，而不是一句「请重启」。
        const retried = await retryHttpsAfterSetup(state);
        if (retried) result.httpsRetry = retried;
      }
      if (!target.ok) result.wpsTargetWarning = target;
      state.lastSetupAt = new Date().toISOString();
      state.lastSetupOk = result.ok;
      // manual 里是需要用户自己做的动作（点信任、退出重开 WPS、证书要管理员权限），
      // 原样交给面板去显示。
      const summary = summarizeSetup(await inspect({ wpsAddinUrl: config.wpsAddinUrl, officeBaseUrl: config.officeBaseUrl, manifestText }));
      const currentOfficeTarget = checkOfficeRegistrationTarget(state, config.officeBaseUrl);
      if (!currentOfficeTarget.ready) result.officeTargetWarning = currentOfficeTarget;
      return json(200, { ...result, summary: { ...summary, ready: summary.ready && target.ok && currentOfficeTarget.ready === true }, officeTarget: currentOfficeTarget });
    }

    // 信任根证书：只在用户核验过面板上显示的 SHA-1 指纹并明确点击之后调用。
    // 指纹由前端原样回传，证书脚本与 certificate-settings.json 记录值比对一致才写 CurrentUser\Root。
    if (path === '/pane/setup/trust' && method === 'POST') {
      const body = await readJson(request);
      // 路由不替调用方补指纹：没有用户核验过的那个值就不该动根存储。
      // 形状校验放在这里，真正的「与记录值比对」在证书脚本里。
      const thumbprint = String(body?.thumbprint || '').trim().replace(/[\s:-]/g, '');
      if (!/^[0-9a-fA-F]{40}$/.test(thumbprint)) {
        return fail(400, 'TRUST_THUMBPRINT_REQUIRED', '缺少有效的根证书 SHA-1 指纹（应为 40 位十六进制），已拒绝写入根存储。');
      }
      const result = await trust({ thumbprint });
      state.lastTrustAt = new Date().toISOString();
      state.lastTrustOk = result.ok === true;
      // 信任之后证书链才完整，监听可能从「证书缺失/不受信任」变成可启动，这里重试一次。
      const retried = result.ok === true ? await retryHttpsAfterSetup(state) : null;
      if (retried) result.httpsRetry = retried;
      const status = await inspect({ wpsAddinUrl: config.wpsAddinUrl, officeBaseUrl: config.officeBaseUrl, manifestText: await loadManifest().catch(() => null) });
      const summary = summarizeSetup(status);
      const wpsTarget = checkWpsRegistrationTarget(state, config.wpsAddinUrl);
      const officeTarget = checkOfficeRegistrationTarget(state, config.officeBaseUrl);
      return json(200, { ...result, summary: { ...summary, ready: summary.ready && wpsTarget.ok && officeTarget.ready === true }, wpsTarget, officeTarget });
    }

    return fail(404, 'NOT_FOUND', `面板接口不存在：${method} ${path}`);
  } catch (error) {
    return fail(
      statusOf(error),
      error?.code || 'INTERNAL_ERROR',
      error?.message || String(error),
      error?.details || {},
    );
  }
}
