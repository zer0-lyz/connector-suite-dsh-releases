// 登记一个状态查询工具，可以直接在 DSH 对话里检查插件是否正常。
// tools 服务用可选方式获取（ctx.get），拿不到就跳过，不影响插件其它部分。
import { BRIDGES } from './legacyBridge.js';
// 版本号和面板显示的是同一个值：都来自 routes.js 从 package.json 读出的 PRODUCT_VERSION。
import { PRODUCT_VERSION } from './routes.js';

export function registerStatusTool(ctx, state) {
  let tools = null;
  try { tools = typeof ctx.get === 'function' ? ctx.get('tools') : null; } catch { tools = null; }
  if (!tools || typeof tools.register !== 'function') return () => {};

  const off = tools.register({
    name: 'connector_suite_status',
    isConcurrencySafe: () => true,
    description: '查看 Connector Suite 插件的运行状态：DSH 接口地址、固定端口、已登记的工具数。文档读写失败时先用它排查。',
    parameters: { type: 'object', properties: {}, additionalProperties: false },
    output: { schema: { type: 'object' }, render: (_args, result) => [{ type: 'text', text: JSON.stringify(result, null, 2) }] },
    async execute() {
      // 端口是插件自己开的，就绪与否 index.js 说了算，这里只读不探测：
      // 探测要发一次网络请求，插件没起来时既慢又会把"端口被占"和"进程没跑"混成一件事。
      const httpPort = state.fixedPort ?? null;
      const httpsPort = state.httpsPort ?? null;
      const ports = { wps: httpPort, office: httpsPort };
      const portErrors = { wps: state.fixedPortError ?? null, office: state.httpsPortError ?? null };
      const bridges = BRIDGES.map((bridge) => {
        const port = ports[bridge.id] ?? null;
        const error = portErrors[bridge.id] ?? null;
        return { id: bridge.id, label: bridge.label, url: port ? `${bridge.scheme}://${bridge.host}:${port}` : '', reachable: Boolean(port) && !error, error };
      });
      return {
        plugin: 'connector-suite-dsh',
        version: PRODUCT_VERSION,
        running: true,
        startedAt: state.startedAt,
        dshOrigin: state.dshOrigin ?? '（未取得）',
        fixedPort: httpPort,
        fixedPortError: state.fixedPortError ?? null,
        httpsPort,
        httpsPortError: state.httpsPortError ?? null,
        bridges,
        documentToolCount: state.documentToolCount ?? 0,
        documentTools: state.documentTools ?? [],
        documentToolsIndependent: state.documentToolsIndependent ?? [],
        documentToolIndependentCount: state.documentToolsIndependent?.length ?? 0,
        documentToolsAliases: state.documentToolsAliases ?? [],
        documentToolAliasCount: state.documentToolsAliases?.length ?? 0,
        documentToolsSkipped: state.documentToolsSkipped ?? [],
        documentToolsFailed: state.documentToolsFailed ?? [],
        documentToolsMissingSchemas: state.documentToolsMissingSchemas ?? [],
        lastBindAt: state.lastBindAt ?? null,
        lastBindDocument: state.lastBindDocument ?? null,
        note: '文档读写走插件自己的会话库，端口是插件自己开的（bridges）。某个端口 reachable 为 false 时，对应一侧的加载项连不上。',
      };
    },
  });
  return off;
}
