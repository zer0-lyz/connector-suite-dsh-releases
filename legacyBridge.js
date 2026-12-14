// 插件自己的两个固定端口，以及"某个文档属于哪一侧"的归属判断。
//
// 绑定和文档读写都走插件自己的会话库（sessionStore / bindingStore），
// 不经过本机另装的原版后台。这里剩下的两件事：
//   - bindTools.js 取 bridgeIdForHost，给文档打上"属于哪一侧"的标记；
//   - statusTool.js 用 BRIDGES 拼出状态里展示的两个地址。
//
// 端口还是插件自己那两个：WPS 加载项走 http，Office 加载项只认 https。
// base 是写死的默认地址（清单里按这个来）；scheme/host 拆出来，
// 是因为端口号要等 index.js 真监听起来才知道，状态展示得用实际端口拼地址。
//
// 之前这里还有一个 probeBridge（发请求探测端口在不在服务）。插件自己开的端口
// 就绪与否 index.js 说了算，读 state 比发网络请求又快又不会把"端口被占"和
// "进程没跑"混成一件事，所以那个函数删掉了，状态展示改为只读 state。

/**
 * 插件自己的两个固定端口：WPS 加载项走 http，Office 加载项只认 https。
 */
export const BRIDGES = [
  {
    id: 'wps',
    label: 'WPS',
    scheme: 'http',
    host: '127.0.0.1',
    base: process.env.WPS_CONNECTOR_BRIDGE_URL || 'http://127.0.0.1:40260',
  },
  {
    id: 'office',
    label: 'Office',
    scheme: 'https',
    host: 'localhost',
    base: process.env.OFFICE_CONNECTOR_BRIDGE_URL || 'https://localhost:40261',
  },
];

/** 文档 host 的取值：WPS 用 et/wpp，Office 用 Excel/Word。 */
export function bridgeIdForHost(host) {
  const text = String(host || '').toLowerCase();
  if (text === 'excel' || text === 'word' || text.startsWith('excel') || text.startsWith('word')) return 'office';
  return 'wps';
}
