# Connector Suite · DSH 插件形态

> **发行仓库说明**：本仓库只包含发行包中的可读源码和资源，不含私有开发历史（开发仓库保持私有）。当前源码对应 **v0.3.9**，自 v0.3.3 起适用个人非商业许可（见下方「许可 / License」与 [LICENSE](./LICENSE)）。
>
> 下载安装包：[v0.3.9](https://github.com/zer0-lyz/connector-suite-dsh-releases/releases/tag/v0.3.9) · [v0.3.8](https://github.com/zer0-lyz/connector-suite-dsh-releases/releases/tag/v0.3.8) · [v0.3.3](https://github.com/zer0-lyz/connector-suite-dsh-releases/releases/tag/v0.3.3) · [v0.2.4 历史测试包（MIT）](https://github.com/zer0-lyz/connector-suite-dsh-releases/releases/tag/v0.2.4)。v0.2.5 及更早版本依 MIT 发布，既有权利不受后续版本许可变更影响（历史 MIT 文本见 [LICENSE-MIT-LEGACY](./LICENSE-MIT-LEGACY)）。首次配置可能需要手动信任证书和加载项，请先在测试副本中使用。


## 许可 / License

**个人非商业免费；企业或其他组织的内部使用、为客户提供服务时使用、商业分发须事先取得商业授权。**

- 免费使用范围：自然人为其本人非商业学习和个人使用目的，使用、复制、修改与非商业分发本版本的受许可材料（须保留版权与许可声明）。
- 个人作为员工、承包人或以其他身份为单位业务或利益使用、或为客户提供服务时使用（无论是否直接收费、是否使用个人设备），不属于个人非商业使用，须事先取得书面商业授权。
- 商业授权联系：https://github.com/zer0-lyz 。完整条款见 [LICENSE](./LICENSE)。
- **历史许可不受影响**：v0.2.5 及更早版本依 MIT 许可证发布，已依 MIT 取得的权利继续有效；历史 MIT 文本见 [LICENSE-MIT-LEGACY](./LICENSE-MIT-LEGACY)。v0.2.6 起的新增材料适用上述条款。
- 第三方材料（包括运行时从微软加载的 Office.js 等）仍按各自许可处理。

在 DeepSeek Harness 进程内提供 Office / WPS 加载项的接口。装上插件后不需要独立后台程序、不需要开机自启任务、不需要额外安装运行环境。

## 安装后能做什么

装好插件，打开 Office 或 WPS 文档，DSH 里的助手就能读写表格和文档内容。

## WPS 独立版：重要说明

- DSH 插件内置独立的 WPS 加载项；在 DSH 插件市场安装或通过插件界面添加本地 bundle 后，完全重启 DSH，再在连接器面板使用「一键配置」或调用 `connector_suite_wps_setup`。首次在 WPS 打开 **Connector Suite DSH** 时可能需要手动信任并重启 WPS；保持 DSH 运行。
- WPS 专用配置仅注册新的独立 WPS 加载项，不修改 Office 或证书，不移除、重写原版 WPS 加载项。WPS 注册目录仍为系统既有位置。新旧加载项能否并存需确认原版入口仍指向其原后台；若旧条目曾被其他操作改址，本配置不会自动恢复它。
- 新 WPS 功能区仅提供 DSH 连接状态；文档绑定和解绑在连接器面板或目标 DSH 对话中完成。加载项检查服务身份后才使用桥接协议，不接受本地存储的桥接地址覆盖。
- 新插件绑定状态默认保存在 `~/.local/share/connector-suite-dsh/runtime/`（Windows 为 `%LOCALAPPDATA%\connector-suite-dsh\runtime\`），不会自动读取或改写旧版绑定；使用新插件需要重新绑定。只对用户明确授权且绑定本对话的文档进行操作。
- 在对话中使用 `connector_suite_et_*` / `connector_suite_wpp_*`，避免同名无前缀工具被旧插件占用。先调用 `connector_suite_list_documents`，对用户指定文档调用 `connector_suite_bind_document`，操作前读取、写后回读。
- 插件市场收录状态以实际发布为准；干净机器首次配置、WPS Ribbon、窗口关闭/另存、独立文档实写和 Office 兼容仍需按你自身的宿主版本复验。

## 安装

在 DSH「插件 → 添加插件」选择本地 bundle 目录，或在正式上架后从市场安装。安装后完全重启 DSH，并通过面板的一键配置注册 WPS 加载项；必要时按宿主提示信任并重启 WPS。当前私有仓及市场上架状态需以实际发布为准。

### 安装、升级与重启（v0.3.9）

本仓库没有需要运行的构建脚本（纯 ESM + 静态资源）；发行时在开发仓根目录执行 `npm pack`，得到 `local-connector-suite-dsh-0.3.9.tgz`，解压后通过 DSH「插件 → 添加插件」添加本地 bundle 目录（或按市场/链接安装方式）。

升级步骤：

1. 保留原 `~/.local/share/connector-suite-dsh/runtime/`（绑定与对话状态不会随版本变化；不要删除）。如使用本地 clone，更新到 v0.3.9 并重新打包/替换 bundle。
2. **完全退出并重启 DSH**（菜单退出或 `Cmd+Q`/关闭进程，不是刷新页面）：DSH 启动时才加载插件代码与工具白名单；本版新增 10 个工具、文档工具总数 190，未重启时旧进程看不到新工具，也可能仍返回 `Unsupported command`。
3. 重启后 WPS 侧 `pane.html`/`runtime.html` 的脚本缓存标记已更新为 `20261222-dsh.1`，重新打开 WPS 或重启 WPS 让加载项载入新 `main.js`。Office 侧 `taskpane.js` 与 `assets/office/manifest.xml` 的缓存标记已更新为 `20261222-merge-cells.1`；安装时 manifest 会复制到加载项目录，因此之前注册过 Office 加载项的环境建议重跑一次「一键配置」刷新清单，再关闭并重开 Office 任务窗格。
4. 文档绑定数据不需要重新绑定；若未注册过 Office 加载项或证书丢失，按面板「一键配置」与信任提示处理。

### 换机器要改什么

| 项 | 说明 |
|---|---|
| 绑定与对话状态 | 默认存于 `~/.local/share/connector-suite-dsh/runtime/`（Windows 为 `%LOCALAPPDATA%\connector-suite-dsh\runtime\`），与旧后台隔离；现有旧目录的绑定不会自动迁移，请在本插件重新绑定 |
| 固定端口 | 默认 40260（http）/ 40261（https），被占用时插件会降级并记日志 |
| 系统适配 | macOS 与 Windows 都已适配 `setup.js`；Windows 的证书信任走 `Cert:\CurrentUser\Root`、Office 加载项靠注册表注册，与 macOS 不同。实现与实机结论见 `docs/windows.md`，开发注意事项见 `docs/WINDOWS-DEV-GUIDE.md`。两端均已在真机宿主上验证，macOS 回归在 CI 的 `macos-latest` 上持续执行 |

## 首次使用要配置一次

面板「一键配置」覆盖本插件的证书、Office 清单和 WPS 注册；也可只执行 WPS 专用配置。完整配置使用独立证书目录、Office 清单文件名和加载项 ID，不主动改写旧版 Office 清单。WPS 注册与其他加载项共享宿主配置文件，配置期间应避免同时修改加载项。

| 你说 | 工具 | 做什么 |
|---|---|---|
| 预览 WPS 一键配置 | `connector_suite_wps_setup`（`dryRun: true`） | 仅检查 WPS 注册，不写入 |
| 一键配置 WPS | `connector_suite_wps_setup` | 注册独立 WPS 加载项并备份现有配置，不触及证书和 Office |
| 一键完整配置 | `connector_suite_setup` | 配置本插件独立证书、Office 清单和 WPS 加载项；首次生成证书后可能需要重启 DSH |
| 连接器插件状态 | `connector_suite_status` | 只读检查：插件是否加载、固定端口是否就绪、上次配置结果 |

重复配置会检查现有状态；证书生成后需重启插件或 DSH，使 HTTPS 加载新证书。macOS 配置会尝试在登录钥匙串信任独立根证书。Windows 上用户先核验根证书 SHA-1 指纹，再在面板上点「我已核验指纹」→「确认信任」，脚本用 `certutil -user -addstore -f Root` 写入当前用户根存储（不需要管理员权限；该新路径尚未在真实 Windows 上复跑，若仍弹出确认框请按提示确认或按面板给出的命令手动信任）。信任后重新运行完整配置并重启 DSH。配置期间请勿同时由其他程序修改 WPS 加载项注册文件，跨进程并发修改尚不能完全排除冲突。

**双端实机验证范围**：macOS 与 Windows 均已在真实宿主上完成以下验证——四宿主（WPS 表格 / WPS 文字 / Excel / Word）的安装、配置与加载项出现；读写与写后回读；保存后关闭再重新打开的持久化；真实证书的 Windows 集成测试；Excel 覆盖保护与 WPS 表格结构保护；新旧插件并存。**宿主版本号未记录**（macOS 与 Windows 两侧均待补），因此「已验证」不覆盖你自身的具体版本组合，升级宿主后请复验。

**加载项信任提示**：Office 或 WPS 首次打开加载项时若出现信任提示，需要用户自行确认；该步骤已在 macOS 与 Windows 真机上走通。这与根证书指纹核验和信任是不同步骤。

## 工作方式

插件在两个地方提供接口：

| 位置 | 地址 | 谁用 |
|---|---|---|
| 固定端口 | `http://127.0.0.1:40260/api/*` | 加载项（地址固定，不受 DSH 端口变化影响） |
| DSH 端口 | `http://127.0.0.1:<DSH端口>/api/connector/*` | 调试用，DSH 每次启动端口会变 |

固定端口上两种前缀都认（`/api/handshake` 和 `/api/connector/handshake` 都返回 200），加载项用的是前者。

访问需要先握手拿标识：

```bash
# 1. 握手（无需标识）
curl http://127.0.0.1:40260/api/handshake

# 2. 带标识访问
curl -H "x-connector-token: <上一步返回的 token>" \
     http://127.0.0.1:40260/api/sessions
```

安全边界：只监听 `127.0.0.1`；跨站请求（`sec-fetch-site: cross-site`）直接拒绝；无标识或标识错误返回 401。这些措施不能防范同一操作系统用户下的恶意进程；HTTP 请求体中的对话号也不能认证请求来自对应对话。

## 接口

| 接口 | 说明 |
|---|---|
| `GET /api/connector/health` | 存活检查 |
| `GET /api/connector/handshake` | 取访问标识 |
| `GET /api/connector/ping` | 连通检查 |
| `POST /api/connector/echo` | 回显测试 |
| `GET /api/connector/sessions` | 在线文档列表 |
| `POST /api/connector/sessions/register` | 加载项注册文档 |
| `POST /api/connector/sessions/reconcile` | 加载项上报"还开着哪些文档"，服务端按清单对齐并清掉已关闭的会话 |
| `GET /api/connector/sessions/{id}/binding` | 读取项目绑定；POST / DELETE 返回 403，不能通过 HTTP 修改绑定 |
| `POST /api/connector/sessions/{id}/heartbeat` | 加载项心跳（带当前选区） |
| `GET /api/connector/sessions/{id}/commands/next` | 加载项拉取待执行命令 |
| `POST /api/connector/commands/{id}/result` | 加载项回传执行结果 |
| `POST /api/connector/tools/{组}/{名}` | 返回 403；文档操作须使用当前 DSH 对话中的工具 |
| `GET /api/connector/tools/schema` | 工具清单 |
| `POST /api/connector/call` | 仅转发允许的 `/api` 接口；不能绕过受限接口的 403 |
| `GET /api/connector/clipboard` | 读系统剪贴板 |
| `POST /api/connector/clipboard` | 写系统剪贴板 |
| `POST /api/connector/deepseek/sessions` | 返回 403；请使用当前对话的文档列表工具 |
| `POST /api/connector/deepseek/tool` | 返回 403；请使用当前对话的文档工具 |

为避免未经认证的 HTTP 请求冒充对话，上述受限接口不再兼容原版的写入或调用行为；加载项依赖这些接口的部分 Office/WPS 功能可能失效，须经实机验证。旧绑定不应自动接管：只有用户在面板上点「重新绑定」时，才用当前对话覆盖旧记录。

## 配置项

| 配置项 | 默认值 | 说明 |
|---|---|---|
| `fixedPort` | `40260` | 加载项访问的固定端口（https 固定用 40261，不可配） |
| `officeBaseUrl` | `https://localhost:40261` | Office 加载项页面地址 |
| `wpsAddinUrl` | `http://127.0.0.1:40260` | WPS 加载项页面地址 |

改端口或地址后重新执行一次 `connector_suite_setup`。

## 怎么用（三种入口）

### 1. 斜杠技能（推荐，明确指定）

插件自带三个技能，在对话输入框打 `/` 就能看到：

| 技能 | 什么时候用 |
|---|---|
| `/connector-suite-dsh` | 不确定是 WPS 还是 Office，或者两种都有 |
| `/connector-suite-dsh-wps` | 只操作 WPS 表格 / WPS 文字 |
| `/connector-suite-dsh-office` | 只操作 Excel / Word |

这些是本插件独立的技能名称，不覆盖旧插件的同名入口。只操作用户明确授权并绑定当前对话的文档：列文档 → 按需绑定 → 读取 → 写入后回读。

### 2. 直接说人话

不用打斜杠。说"读一下这个表格 A1 到 D20""把这段文字加粗""在文档里插入一张表"就行——技能 description 里写了触发条件，模型会自动路由过去。

### 3. 侧边栏面板

右侧栏「连接器」显示后台连通状态、当前项目与对话，以及打开文档的绑定占用情况。面板跟随当前打开的对话，对话号来自客户端，项目归属通过 DSH 目录核对。

面板分为两块：

- **打开着的文档**：列出此刻打开着的、还没有绑定到当前对话的文档。未绑定的文档右侧有「绑定」按钮；被其他对话绑定的文档会显示「绑定在：对话名」，右侧有「解绑」和「改绑到这里」两个按钮，解绑后文档变为未绑定，改绑则直接绑定到当前对话。
- **当前对话绑定总览**：列出当前对话绑定过的全部文档，包括已经关闭的文档，每条标明「已打开」或「未打开」，都可以逐条解绑（未打开的文档解绑时删除当前对话的绑定记录）；在线的绑定多于一个时，还会出现「全部解绑」。

绑定到当前对话的文档只出现在总览里，不再重复出现在「打开着的文档」中。切换对话时，两块内容会一起切换。也可以在目标 DSH 对话中直接说「把当前打开的 WPS 表格绑定到这个对话」。每个文档各自绑定和解绑，绑定新文档不会自动解除已有文档的绑定。

没有项目编号的旧记录显示为「旧绑定」，右侧有「重新绑定」按钮；点击后用当前对话重新绑定这个文档，同时清掉旧记录。直接调用绑定工具而不带接管标志时，旧记录仍然拒绝接管。

旧规则留下的记录没有项目编号，无法确认原来属于哪个对话。文档列表中 `ownership: legacy` 和 `bindingDiagnostic` 只说明这条记录无法验证归属，不显示其他对话的身份或内容。处理方式是在面板上点「重新绑定」，由用户明确用当前对话覆盖旧记录；旧记录在重新绑定或解绑时一并清除。插件默认状态位于 `~/.local/share/connector-suite-dsh/runtime/`（Windows 为 `%LOCALAPPDATA%\connector-suite-dsh\runtime\`），环境变量可能覆盖实际路径。

### 绑了多个文档之后

调用文档工具时必须带 `sessionId`（面板和技能都会提示），否则原版后台会报「多个文档绑定了当前对话，请指定文档」。工具参数里本来就支持 `sessionId`，直接传就行。

## 工具

登记进 DSH 对话的文档工具共 190 个，按 `documentTools.js` 里的 `ALLOWED` 白名单放行，全部以 `connector_suite_` 前缀注册。白名单只收录两侧加载项里真的有 `command.toolName` 分支的能力：宣告了但没有处理器的工具一旦登记，DSH 里能调到、发到加载项必抛 `Unsupported command`，所以不放行。

| 族 | 数量 | 例子 |
|---|---|---|
| `connector_suite_et_*` WPS 表格 | 30 | `connector_suite_et_read_range` `connector_suite_et_write_blocks` `connector_suite_et_format_range` |
| `connector_suite_wpp_*` WPS 文字 | 92 | `connector_suite_wpp_read_document_text` `connector_suite_wpp_insert_text` `connector_suite_wpp_apply_style` |
| `connector_suite_excel_*` Excel | 34 | `connector_suite_excel_read_range` `connector_suite_excel_write_blocks` `connector_suite_excel_format_range` |
| `connector_suite_word_*` Word | 34 | `connector_suite_word_read_tables` `connector_suite_word_insert_text` `connector_suite_word_format_paragraphs` |
| `connector_suite_*` 插件自带 | 6 | `connector_suite_list_documents` `connector_suite_bind_document` |

随包的两份工具定义（`assets/shared/toolSchemas.js` 141 条、`officeToolSchemas.js` 98 条，共 239 条）比白名单多 49 条，分两类，都不放行：

- **加载项没有实现**：表格格式模板的保存 / 列出 / 应用 / 删除（`wpp.*` 与 `word.*` 各 4 条）、`word.capture_table_format`、`wpp.apply_table_settings`。
- **面板与同步编排**：`office.*` 25 条（项目 / 线程绑定、Excel↔Word 数据源与表同步、Agent 指令收发）和 `wps.*` 13 条（`wps.batch`、`wps.open_pane`、`wps.save_binding` 等）。这些由 DSH 侧发起，加载项面板不做入口。

**合并单元格工具（v0.3.9 补齐）。** 四端各补齐三件套：`et.merge_cells` / `et.unmerge_cells` / `et.read_merged_cells`、`wpp.merge_table_cells` / `wpp.unmerge_table_cells` / `wpp.read_merged_cells`（后两件套中 `read_merged_cells` 与 `apply_merged_cells` 由旧版升级，`unmerge_table_cells` 为新增）、`excel.merge_cells` / `excel.unmerge_cells` / `excel.read_merged_cells`、`word.merge_table_cells` / `word.unmerge_table_cells` / `word.read_merged_cells`（DSH 注册名把点换成下划线并加 `connector_suite_` 前缀）。旧工具 `et.format_range`、`excel.format_range` 的 `merge` / `unmerge` 参数和 `wpp.merge_table_cells` / `wpp.apply_merged_cells` 继续兼容。约定：WPS 表格 ET、WPS 文字 WPP 与 Excel 的表格坐标对用户为 1-based（返回 `indexBase: 1`）；Word 保持其原有 0-based 索引（返回 `indexBase: 0`）。合并前检查与其他合并区的部分重叠并返回 `MERGE_OVERLAP`（不静默破坏）；Excel 合并多个非空单元格默认拒绝（`MERGE_WOULD_DISCARD_VALUES`），传 `allowDataLoss: true` 才丢弃并列出 `discardedCells`；WPS 文字与 Word 保留左上角值与既有单元格内容，合并前读取 `beforeTexts`，合并后回读 `mergedText`（Word）并列出缺失的 `missingTexts`、以 `contentPreserved` 标记是否保留。WPS 表格切穿已有合并区去合并返回 `UNMERGE_PARTIAL_REGION`；Excel/Word 部分切穿按原合并区边界拒绝并逐项报错（Excel 报 `UNMERGE_PARTIAL_REGION`，Word 对部分切穿返回含 error 的逐项结果且 `verified: false`）。合并后通过宿主原生读回（ET `MergeArea`、WPP OOXML、Excel `getMergedAreasOrNullObject`、Word OOXML）确认；Excel 需 ExcelApi 1.13，旧宿主不支持时返回 `HOST_UNSUPPORTED`。`read_merged_cells` 在当前范围内列出完整合并区，并在结果中给出 `partial` / `partialCount` / `partialMergedCells` 标记超出当前扫描范围的合并区。**未在四个真实宿主上验证**（本次仅 Node mock 自动化测试），首次使用请在小样例副本上按宿主分别复验。

**无前缀别名默认不注册。** 同一份能力同时以 `mcp__connectors__*`、`connector_suite_*`、无前缀别名三份注入时，单次请求的工具数会突破上游模型的 1000 上限（实测 zai 返回 `400 code 1214`），整轮请求失败——无前缀别名是纯冗余，所以默认不登记。需要旧名字时在插件配置里设 `registerLegacyAliases: true` 打开。

## 与原版的关系

原版（独立后台程序 + 开机自启 + 安装器）继续保留、照常可用。新插件默认使用独立绑定文件，不读取、迁移或改写原版绑定；切换后需在新插件重新绑定文档。请不要让两边同时操作同一个文档。显式设置 `WPS_CONNECTOR_RUNTIME_ROOT`、`WPS_CONNECTOR_BINDINGS_PATH` 或 `WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH` 仍可覆盖路径；不要把它们指向旧后台目录，否则无法保证隔离。

## 已知限制

- DSH 没开的时候加载项用不了（接口在 DSH 进程内）
- 固定端口被占用时，加载项只能通过 DSH 端口访问，而 DSH 端口每次启动都会变
- macOS 与 Windows 都已适配配置工具；两边的证书信任与加载项注册路径不同（Windows 靠注册表 `HKCU\SOFTWARE\Microsoft\Office\16.0\Wef\Developer` 注册 Office 加载项）。Windows 侧适配后的 macOS 代码路径已在 macOS 真机上复跑回归
- Excel 侧没有保存工具（改动在用户窗口里实时生效），要落盘得用户自己按保存

## 文件

| 文件 | 作用 |
|---|---|
| `index.js` | 入口：登记路由、固定端口、工具 |
| `routes.js` | 接口处理 + 固定端口监听 |
| `sessionStore.js` | 文档会话与命令队列 |
| `bindingStore.js` | 项目绑定读写 |
| `toolRunner.js` | 工具调用分发 |
| `clipboard.js` | 系统剪贴板读写 |
| `setup.js` | 一键配置实现 |
| `setupTool.js` | 配置工具 |
| `statusTool.js` | 状态查询工具 |
| `bindTools.js` | 列文档 / 绑定 / 解绑工具 |
| `documentTools.js` | 190 个文档工具的登记与撞名跳过 |
| `paneRoutes.js` | 侧边栏面板接口 |
| `client.js` | 侧边栏面板前端 |
| `skills/` | 三个独立技能：`connector-suite-dsh` / `connector-suite-dsh-wps` / `connector-suite-dsh-office` |
| `assets/shared/toolSchemas.js` | 141 条 WPS 工具定义（随包分发） |
| `assets/shared/officeToolSchemas.js` | 98 条 Office 工具定义（随包分发） |
| `assets/office/manifest.xml` | Office 加载项清单模板 |
| `assets/office-addin/` | Office 加载项任务窗格页面（`taskpane.html/js/css` 等） |

## 文档列表怎么保持和 WPS 一致

面板列出的文档来自服务端会话表。加载项每 3~6 秒（表格 3 秒、文字 6 秒）向 `POST /api/sessions/reconcile` 报一次"本宿主还开着哪些文档"，服务端按清单对齐：

- 清单里的文档已在册 → 只刷新时间和身份，**不重新注册**（重新注册会清空命令通道的轮询状态，导致命令发不出去）
- 清单里没有、但同属一个加载项实例的旧会话 → 删除，所以关掉的标签页会从面板消失
- 文档另存成新路径 → 视为另一个文件，旧会话消失、新会话按未绑定出现（绑定不会继承，避免误绑到别的文件）
