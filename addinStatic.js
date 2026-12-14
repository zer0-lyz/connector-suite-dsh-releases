// 加载项静态文件服务。
//
// 为什么需要它：Office 的 manifest.xml 和 WPS 的 ribbon.xml 里写死了加载项页面的地址，
// 原来这些地址由本机另装的原版 bridge（3891 端口那个 server.js）提供。现在插件自己当后台，
// 就得自己把 assets/ 下的页面发出去，否则加载项面板一片空白。
//
// 为什么是白名单而不是"任意路径 + 穿越防护"：
// 加载项页面引用的是原版定下的别名路径（/main.js、/shared/table-format-panel.js、/addin/taskpane.html），
// 和磁盘目录结构对不上，还有两处跨目录（共享模块放在 assets/shared）。用白名单既能表达这些别名，
// 又顺带保证 assets/shared/toolSchemas.js.bak 这类不该给浏览器的文件永远拿不到——
// 表外路径一律 404，穿越攻击连匹配的机会都没有。
import { readFile, stat } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { extname, resolve, sep } from 'node:path';

/** 静态文件根目录：随插件打包的 assets/。 */
export const ASSETS_ROOT = resolve(fileURLToPath(new URL('./assets/', import.meta.url)));

const CORS_HEADERS = {
  'access-control-allow-origin': '*',
  'access-control-allow-methods': 'GET,HEAD,OPTIONS',
  'access-control-allow-headers': 'content-type, authorization, x-connector-token',
};

/**
 * 扩展名 → content-type。没列到的统一给 octet-stream，
 * 让浏览器按"下载"处理而不是猜类型（猜错会把脚本当 HTML 执行）。
 */
const CONTENT_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.json': 'application/json; charset=utf-8',
  '.xml': 'application/xml; charset=utf-8',
};

const contentTypeFor = (filePath) => CONTENT_TYPES[extname(filePath).toLowerCase()] || 'application/octet-stream';

const jsonResponse = (status, body) => new Response(JSON.stringify(body, null, 2), {
  status,
  headers: { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', ...CORS_HEADERS },
});

const notFound = (pathname) => jsonResponse(404, {
  ok: false,
  error: { code: 'NOT_FOUND', message: `静态文件不存在：${pathname}`, details: { path: pathname } },
});

const forbidden = (pathname) => jsonResponse(403, {
  ok: false,
  error: { code: 'FORBIDDEN', message: '不允许访问 assets 目录以外的文件', details: { path: pathname } },
});

// ── 别名白名单 ──────────────────────────────────────────────────────────
// 每一项：请求路径 → assets/ 下的相对路径。两处跨目录（sourceFileMatcher / tableFormatPanel）
// 在原版里指向 vendor/connector-shared，插件侧对应 assets/shared。
// 图片按实际存在的文件名逐个列出，不用通配符：多放行一个名字就是多一份攻击面。
const WPS = 'wps-addin/';
const OFFICE = 'office-addin/';
const SHARED = 'shared/';

const EXACT_ROUTES = new Map([
  // WPS 加载项注册的是根地址，所以页面和脚本都挂在根上
  ['/runtime.html', `${WPS}runtime.html`],
  ['/pane.html', `${WPS}pane.html`],
  ['/main.js', `${WPS}main.js`],
  ['/connectorSuiteUi.js', `${WPS}connectorSuiteUi.js`],
  ['/tableFormatPanel.js', `${WPS}tableFormatPanel.js`],
  ['/ribbon.xml', `${WPS}ribbon.xml`],
  ['/icon.png', `${WPS}icon.png`],
  // 跨目录：共享模块不在加载项目录里
  ['/sourceFileMatcher.js', `${SHARED}sourceFileMatcher.js`],
  ['/shared/table-format-panel.js', `${SHARED}tableFormatPanel.js`],
  // Office manifest 里写的是 /addin/ 前缀
  ['/addin/taskpane.html', `${OFFICE}taskpane.html`],
  ['/addin/taskpane.js', `${OFFICE}taskpane.js`],
  ['/addin/taskpane.css', `${OFFICE}taskpane.css`],
  ['/addin/connectorSuiteUi.js', `${OFFICE}connectorSuiteUi.js`],
  ['/addin/tableFormatPanel.js', `${OFFICE}tableFormatPanel.js`],
  ['/addin/assets/icon-16.png', `${OFFICE}assets/icon-16.png`],
  ['/addin/assets/icon-32.png', `${OFFICE}assets/icon-32.png`],
  ['/addin/assets/icon-64.png', `${OFFICE}assets/icon-64.png`],
  ['/addin/assets/icon-80.png', `${OFFICE}assets/icon-80.png`],
  // WPS ribbon 引用的三张图标
  ['/images/agent.svg', `${WPS}images/agent.svg`],
  ['/images/connector.svg', `${WPS}images/connector.svg`],
  ['/images/js-debug.svg', `${WPS}images/js-debug.svg`],
]);

/** `/` 和 `/index.html` 的归属取决于查询串，见 resolveTarget。 */
const ROOT_PATHS = new Set(['/', '/index.html']);

/**
 * 把请求路径翻译成 assets 下的相对路径。
 * 返回 null 表示不在白名单里。
 *
 * `/index.html` 是唯一"同名不同文件"的特例：原版里它既是运行时入口又是面板入口，
 * 靠 ?doc= / ?session= / ?view= 区分。加载项带着这三个参数之一进来时要的是面板，
 * 不带时才是运行时页——顺序不能反，否则面板会被 runtime.html 顶掉。
 */
export function resolveTarget(pathname, searchParams) {
  if (ROOT_PATHS.has(pathname)) {
    const wantsPane = pathname === '/index.html'
      && (searchParams.has('doc') || searchParams.has('session') || searchParams.has('view'));
    return wantsPane ? `${WPS}pane.html` : `${WPS}runtime.html`;
  }
  return EXACT_ROUTES.get(pathname) || null;
}

/** 解析后的绝对路径必须落在 assets 根目录内，否则就是穿越。 */
function isInsideRoot(absolutePath, assetsRoot) {
  return absolutePath === assetsRoot || absolutePath.startsWith(assetsRoot + sep);
}

/**
 * 处理一个静态文件请求。
 * 匹配的是未解码的原始路径：百分号编码（%2e%2e 之类）永远匹配不到白名单，
 * 所以穿越在第一关就被挡掉；下面的根目录检查只是第二道保险。
 * @returns {Promise<Response>}
 */
export async function handleAddinStatic(request, { assetsRoot = ASSETS_ROOT } = {}) {
  const url = new URL(request.url || '/', 'http://127.0.0.1');
  const pathname = url.pathname;
  const method = (request.method || 'GET').toUpperCase();

  // manifest 和 ribbon 都引用了 /health，加载项启动时靠它确认后台活着。
  if (pathname === '/health') {
    return jsonResponse(200, { ok: true, name: 'connector-suite-dsh', time: new Date().toISOString() });
  }

  // 方法检查放在读文件之前：POST 一个静态路径不该触发任何磁盘访问。
  if (method !== 'GET' && method !== 'HEAD') {
    return jsonResponse(405, {
      ok: false,
      error: { code: 'METHOD_NOT_ALLOWED', message: '静态文件只支持 GET 和 HEAD', details: { method } },
    });
  }

  const target = resolveTarget(pathname, url.searchParams);
  // 表外路径一律 404。目录请求（以 / 结尾，除根以外）同样落在这里：不列目录。
  if (!target) return notFound(pathname);

  const absolutePath = resolve(assetsRoot, target);
  if (!isInsideRoot(absolutePath, assetsRoot)) return forbidden(pathname);

  let info;
  try {
    info = await stat(absolutePath);
  } catch {
    return notFound(pathname);
  }
  // 白名单里的名字理论上都是文件；命中目录也当没找到，保持"不列目录"的口径。
  if (!info.isFile()) return notFound(pathname);

  const headers = {
    'content-type': contentTypeFor(absolutePath),
    'content-length': String(info.size),
    // manifest 的地址带 ?v= 版本号，浏览器缓存不会拿到旧文件；这里只要求每次回源确认。
    'cache-control': 'no-cache',
    'x-content-type-options': 'nosniff',
    ...CORS_HEADERS,
  };
  if (method === 'HEAD') return new Response(null, { status: 200, headers });
  return new Response(await readFile(absolutePath), { status: 200, headers });
}

/** 这个请求该不该走静态服务：接口路径（/api 及其子路径）不算。 */
export function isStaticPath(pathname) {
  return pathname !== '/api' && !pathname.startsWith('/api/');
}
