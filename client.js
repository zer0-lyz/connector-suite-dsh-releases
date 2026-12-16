window.__ModuleLoader__.load({
  id: '@local/connector-suite-dsh',
  factory(require) {
    const React = require('react');
    const h = React.createElement;
    const { useState, useEffect, useCallback, useRef } = React;

    const NS = 'connector-suite';
    const PANEL_ID = 'connector-suite';
    const TAB_ID = '@local/connector-suite-dsh/sidebar';
    // 后端接口挂在 DSH 自己的端口上，面板和它同源，直接相对路径即可。
    const PREFIX = '/api/connector';
    const DIAG_KEY = 'connector-suite:diag';

    // ---------- 自诊断 ----------
    // 生产环境看不到控制台，面板出问题时把线索写进 localStorage 和 body 属性，
    // 用户只要把 localStorage['connector-suite:diag'] 的内容发过来就能定位。
    let diagInfo = { version: 'v1' };
    function diag(patch) {
      try {
        diagInfo = { ...diagInfo, ...patch };
        if (typeof localStorage !== 'undefined') localStorage.setItem(DIAG_KEY, JSON.stringify(diagInfo).slice(0, 2000));
        if (typeof document !== 'undefined' && document.body) {
          document.body.setAttribute('data-cs-diag', JSON.stringify(diagInfo).slice(0, 1200));
        }
      } catch (_) {}
      return diagInfo;
    }

    // ---------- 错误边界 ----------
    // DSH 宿主前端的 React 可能是精简 shim（不含 Component）。直接 extends React.Component
    // 会在模块求值阶段抛 "Class extends value undefined is not a constructor"，连带整个
    // factory 失败、侧栏入口消失。所以先探测，没有就用最小构造函数兜底。
    const SafeBase = (React && React.Component) || function ComponentFallback(props) { this.props = props || {}; };
    class ErrorBoundary extends SafeBase {
      constructor(props) { super(props); this.state = { err: null }; }
      static getDerivedStateFromError(err) { return { err }; }
      componentDidCatch(err) { diag({ renderError: String((err && err.stack) || err).slice(0, 800) }); }
      render() {
        if (!this.state.err) return this.props.children;
        return h('div', { style: S.root },
          h('div', { style: S.title }, '连接器'),
          h('div', { style: S.errorBox },
            h('div', { style: { fontWeight: 600, marginBottom: 6 } }, '面板渲染出错，已捕获，以下是原始信息'),
            h('pre', { style: S.pre }, String((this.state.err && this.state.err.stack) || this.state.err))));
      }
    }

    // ---------- 样式 ----------
    // 只用 DSH 主题里真实存在的变量（Theme.listTokens 给出的 14 个）。
    // 之前引用的 --dsw-alias-state-info-primary、--dsw-alias-state-warning-primary、
    // --dsw-alias-fill-l1/l2/l3 都不存在，会静默落到硬编码色，深色模式下面板就花了。
    const OK = 'var(--dsw-alias-state-success-primary,#2e7d32)';
    const BAD = 'var(--dsw-alias-state-error-primary,#c0392b)';
    const S = {
      // 侧栏可以拖得很窄：根节点不设最小宽度，内容在行内换行，而不是把面板撑宽。
      root: { padding: '10px 12px 16px', fontSize: 13, lineHeight: 1.5, color: 'var(--dsw-alias-label-primary,#222)', overflow: 'auto', height: '100%', boxSizing: 'border-box', minWidth: 0, overflowWrap: 'anywhere' },
      // 标题行：名字、版本号、刷新按钮挤在一行。
      head: { display: 'flex', alignItems: 'center', gap: 6, marginBottom: 8 },
      title: { fontSize: 14, fontWeight: 600, letterSpacing: '-0.01em' },
      version: { fontSize: 11, color: 'var(--dsw-alias-label-secondary,#999)', fontVariantNumeric: 'tabular-nums' },
      // 分区靠一条发丝线加上下留白区分，不画卡片边框——侧栏本来就窄，卡片白吃两圈内边距。
      section: { borderTop: '1px solid var(--dsw-alias-border-l1,#ececec)', marginTop: 10, paddingTop: 10 },
      sectionLabel: { fontSize: 11, fontWeight: 600, letterSpacing: '0.02em', color: 'var(--dsw-alias-label-secondary,#999)', marginBottom: 4 },
      // 折叠标题：整行可点，右侧跟一句摘要。折起来时这一行就是该分区的全部内容。
      disclosure: { display: 'flex', alignItems: 'center', gap: 6, width: '100%', padding: 0, border: 'none', background: 'transparent', color: 'var(--dsw-alias-label-secondary,#999)', fontFamily: 'inherit', fontSize: 11, fontWeight: 600, letterSpacing: '0.02em', lineHeight: 'inherit', textAlign: 'left', cursor: 'pointer' },
      disclosureSummary: { marginLeft: 'auto', display: 'flex', alignItems: 'center', gap: 5, fontWeight: 400, letterSpacing: 0, minWidth: 0 },
      foldBody: { marginTop: 6 },
      hint: { fontSize: 12, color: 'var(--dsw-alias-label-secondary,#999)' },
      // 状态行：圆点 + 名称 + 说明。名称列定宽让三行对齐，说明可换行，窄栏下也不会撑宽。
      statRow: { display: 'flex', alignItems: 'baseline', gap: 8, padding: '3px 0' },
      statName: { width: 76, flexShrink: 0, fontSize: 12 },
      statNote: { flex: 1, minWidth: 0, fontSize: 12, color: 'var(--dsw-alias-label-secondary,#999)' },
      dot: { width: 6, height: 6, borderRadius: '50%', flexShrink: 0, alignSelf: 'center' },
      // 两个桥并排，窄栏时整组换行。
      bridgeRow: { display: 'flex', flexWrap: 'wrap', gap: '4px 14px' },
      bridgeItem: { display: 'flex', alignItems: 'center', gap: 6, fontSize: 12 },
      // 每条文档一行：类型、文件名、状态、操作。侧栏窄时后面的元素换到下一行，不会溢出。
      row: { display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 6, padding: '6px 0' },
      docName: { flex: 1, minWidth: 0, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' },
      badge: { fontSize: 11, padding: '0 5px', borderRadius: 4, lineHeight: '18px', background: OK, color: '#fff', flexShrink: 0 },
      tag: { fontSize: 11, padding: '0 5px', borderRadius: 4, lineHeight: '18px', background: 'var(--dsw-alias-bg-layer-1,#f3f3f3)', color: 'var(--dsw-alias-label-secondary,#777)', flexShrink: 0 },
      // 软色标签只换字色、底色和普通标签一样：侧栏里颜色越少越安静。
      badgeSoft: { fontSize: 11, padding: '0 5px', borderRadius: 4, lineHeight: '18px', background: 'var(--dsw-alias-bg-layer-1,#f3f3f3)', color: 'var(--dsw-alias-brand-primary,#2f6fed)', flexShrink: 0 },
      // 被其他对话绑定时用的提示色，和绿色的「已打开」区分开。
      badgeWarn: { fontSize: 11, padding: '0 5px', borderRadius: 4, lineHeight: '18px', background: 'var(--dsw-alias-bg-layer-1,#f3f3f3)', color: 'var(--dsw-alias-state-warn-primary,#b26a00)', flexShrink: 0 },
      btn: { fontSize: 12, padding: '3px 8px', borderRadius: 6, whiteSpace: 'nowrap', border: '1px solid var(--dsw-alias-border-l1,#ddd)', background: 'transparent', color: 'inherit', cursor: 'pointer', flexShrink: 0 },
      btnPrimary: { fontSize: 12, padding: '3px 8px', borderRadius: 6, whiteSpace: 'nowrap', border: 'none', background: 'var(--dsw-alias-brand-primary,#2f6fed)', color: '#fff', cursor: 'pointer', flexShrink: 0 },
      // 解绑按钮：和「绑定」并排放在同一行，颜色用中性灰，避免和主操作抢视线。
      btnGhost: { fontSize: 12, padding: '3px 8px', borderRadius: 6, whiteSpace: 'nowrap', border: '1px solid var(--dsw-alias-border-l1,#ddd)', background: 'transparent', color: 'var(--dsw-alias-label-secondary,#777)', cursor: 'pointer', flexShrink: 0 },
      iconBtn: { display: 'inline-flex', alignItems: 'center', justifyContent: 'center', width: 24, height: 24, padding: 0, borderRadius: 6, border: '1px solid var(--dsw-alias-border-l1,#ddd)', background: 'transparent', color: 'var(--dsw-alias-label-secondary,#777)', cursor: 'pointer', flexShrink: 0 },
      // 提示条改成左侧一道色条：比整圈边框省地方，指向性也更强。
      errorBox: { borderLeft: '2px solid var(--dsw-alias-state-error-primary,#c0392b)', paddingLeft: 8, marginBottom: 8 },
      warnBox: { borderLeft: '2px solid var(--dsw-alias-state-warn-primary,#b26a00)', paddingLeft: 8, marginBottom: 8 },
      pre: { whiteSpace: 'pre-wrap', fontSize: 11, lineHeight: 1.5, margin: 0, wordBreak: 'break-all' },
      toast: { position: 'fixed', top: 14, right: 14, zIndex: 99, padding: '6px 12px', borderRadius: 8, color: '#fff', fontSize: 12, boxShadow: '0 2px 8px rgba(0,0,0,.25)' },
      stepRow: { display: 'flex', alignItems: 'flex-start', gap: 8, padding: '3px 0' },
      stepName: { width: 78, flexShrink: 0, fontSize: 12 },
      stepNote: { flex: 1, minWidth: 0, fontSize: 12, color: 'var(--dsw-alias-label-secondary,#999)', wordBreak: 'break-word' },
      manualList: { margin: '2px 0 0', paddingLeft: 16, fontSize: 12, color: 'var(--dsw-alias-label-secondary,#999)' },
    };

    const HOST_LABEL = { et: 'WPS 表格', wpp: 'WPS 文字', excel: 'Excel', word: 'Word' };
    function hostLabel(host) {
      const key = String(host || '').split('.')[0].toLowerCase();
      return HOST_LABEL[key] || String(host || '未知');
    }

    // ---------- 后端调用 ----------
    // 面板操作只走 DSH 同源路由，禁止将带对话身份的操作回退重放到加载项端口。

    // 一键配置/信任根证书是「执行完了但有步骤没成」：这不是接口错误。
    // 结果里的 steps / manual / httpsRetry 正是用户要看的具体原因和下一步命令，
    // 当成错误丢掉就只剩一句「配置失败：接口返回 200」，等于没告诉用户该敲什么。
    // 判据收紧到只认执行结果：fail() 一律带 error，所以有 error 的一律仍按接口错误处理；
    // 另外必须带 steps（runSetup）或 reason（trustRootCert），空壳 ok:false 不放行。
    function isExecutionResult(payload) {
      return Boolean(payload)
        && payload.ok === false
        && !payload.error
        && (Array.isArray(payload.steps) || typeof payload.reason === 'string');
    }

    // 只有这三条 setup 调用点允许「业务失败结果」原样返回，其余调用点保持严格。
    const EXECUTION_RESULT = { allowExecutionResult: true };

    async function fetchOnce(base, path, init, options) {
      const response = await fetch(base + PREFIX + path, init);
      let payload = null;
      try { payload = await response.json(); } catch { payload = null; }
      const allowExecutionResult = Boolean(options && options.allowExecutionResult);
      if (!response.ok || !payload || (payload.ok === false && !(allowExecutionResult && isExecutionResult(payload)))) {
        const err = payload && payload.error;
        const error = new Error((err && err.message) || `接口返回 ${response.status}`);
        // 接口答了话（哪怕是拒绝），说明这条通道是通的，不要再退到备用通道。
        error.answered = true;
        throw error;
      }
      return payload;
    }

    async function callPane(path, body, options) {
      const init = { method: body === undefined ? 'GET' : 'POST', headers: { 'Content-Type': 'application/json' } };
      if (body !== undefined) init.body = JSON.stringify(body);
      try {
        return await fetchOnce('', path, init, options);
      } catch (error) {
        // 接口已经应答（哪怕是业务拒绝）就原样透出服务端的话；只有网络层失败才说连不上。
        if (error && error.answered) throw error;
        throw new Error('连不上 DSH 同源插件接口：' + String((error && error.message) || error));
      }
    }

    // ---------- 图标 ----------
    function PanelIcon(props) {
      const size = (props && props.size) || 18;
      const active = props && props.active;
      const stroke = active ? 'var(--dsw-alias-brand-primary,#2f6fed)' : 'currentColor';
      return h('svg', { width: size, height: size, viewBox: '0 0 24 24', fill: 'none', stroke, strokeWidth: 1.8, strokeLinecap: 'round', strokeLinejoin: 'round' },
        h('rect', { x: 3, y: 4, width: 18, height: 16, rx: 2 }),
        h('path', { d: 'M3 10h18' }),
        h('path', { d: 'M9 4v16' }));
    }

    // ---------- 一键配置 ----------
    // 三项检查：证书、Office 加载项清单、WPS 加载项注册。
    // 每一项的状态文案都是给人看的，不直接把后端的状态码甩出来。
    const SETUP_ITEMS = [
      { key: 'certificate', label: '本机证书' },
      { key: 'office', label: 'Office 加载项' },
      { key: 'wps', label: 'WPS 加载项' },
    ];

    function setupItemText(key, item) {
      if (!item) return '尚未取得状态';
      if (key === 'certificate') {
        if (item.ok) return '已生成并被系统信任';
        // 信任根证书只写当前用户存储，不需要管理员权限；写成"需要管理员权限"会让人去要权限，
        // 而真正的动作是在下面核验指纹后点一次确认。
        if (item.needsTrust) return '证书在，但系统还没信任（在下方核验指纹后可一键信任）';
        if (item.state === 'missing') return '还没有证书';
        return item.reason || '证书不可用';
      }
      if (key === 'office') {
        if (item.ok) return '清单已写入 Excel 和 Word';
        return `写了 ${item.installed} / ${item.total} 个位置`;
      }
      if (!item.ok) return '还没注册';
      // 注册成立只是「WPS 认这条记录」。这次启动有没有真的把两个组件加载起来是另一件事，
      // 加载项改了注册表没重启 WPS 时会卡在这一步，不能笼统报「已注册」让人以为能用。
      const loaded = item.loaded || {};
      const missing = [!loaded.et && '表格', !loaded.wps && '文字'].filter(Boolean);
      if (!missing.length) return '已注册，表格和文字组件均已加载';
      // 说清是哪两个进程没加载，否则用户不知道该重启什么。
      const procs = [!loaded.et && 'et.exe', !loaded.wps && 'wps.exe'].filter(Boolean).join(' / ');
      return `已注册，但${missing.join('和')}组件这次没加载：请完全退出 WPS（确认任务管理器里没有 ${procs}）后重新打开，再点刷新`;
    }

    /** 指纹按 4 位一组展示，方便肉眼比对；提交给后端的仍是原样 40 位串。 */
    function formatThumbprint(value) {
      const raw = String(value || '').replace(/[^0-9a-fA-F]/g, '').toUpperCase();
      return raw.replace(/(.{4})(?=.)/g, '$1 ');
    }

    function SetupCard(props) {
      const {
        setup, busy, onPreview, onRun, preview, running, runResult, error, open, onToggle,
        trustConfirm, trustResult, onTrustAsk, onTrustCancel, onTrustRun,
      } = props;
      const items = setup ? SETUP_ITEMS.map((def) => ({
        ...def,
        item: setup[def.key],
        ok: Boolean(setup[def.key] && setup[def.key].ok),
        text: setupItemText(def.key, setup[def.key]),
      })) : [];
      const badCount = items.filter((it) => !it.ok).length;
      const manualCount = ((runResult && runResult.manual) || []).length;
      // 折起来时标题行必须自己能说明问题，否则用户看不到「还有事要做」就把它当成已就绪。
      const summaryText = !setup
        ? (busy ? '检查中…' : '尚未取得状态')
        : manualCount > 0
          ? `还有 ${manualCount} 步手工`
          : setup.ready ? '已配置' : `${badCount} 项待处理`;

      return h('div', { style: S.section },
        h('button', {
          style: S.disclosure, onClick: onToggle,
          'aria-expanded': open ? 'true' : 'false',
          title: open ? '收起本机配置详情' : '展开本机配置详情',
        },
          h('svg', {
            width: 10, height: 10, viewBox: '0 0 24 24', fill: 'none', stroke: 'currentColor',
            strokeWidth: 2.5, strokeLinecap: 'round', strokeLinejoin: 'round', style: { flexShrink: 0 },
          }, h('path', { d: open ? 'M6 9l6 6 6-6' : 'M9 6l6 6-6 6' })),
          h('span', null, '本机配置'),
          h('span', { style: S.disclosureSummary },
            items.map((it) => h('span', {
              key: it.key, style: { ...S.dot, background: it.ok ? OK : BAD }, title: it.label + '：' + it.text,
            })),
            h('span', { style: { fontSize: 11, whiteSpace: 'nowrap' } }, summaryText))),

        open && h('div', { style: S.foldBody },
          !setup && h('div', { style: S.hint }, busy ? '正在检查…' : '尚未取得状态'),

          items.map((it) => h('div', { key: it.key, style: S.statRow },
            h('span', { style: { ...S.dot, background: it.ok ? OK : BAD } }),
            h('span', { style: S.statName }, it.label),
            h('span', { style: S.statNote }, it.text))),

          setup?.officeTarget && !setup.officeTarget.ready && h('div', { style: { ...S.hint, marginTop: 4 } }, setup.officeTarget.message || 'Office HTTPS 服务尚未就绪，请重启后检查。'),
          setup?.wpsTarget && !setup.wpsTarget.ok && h('div', { style: { ...S.hint, marginTop: 4 } }, setup.wpsTarget.message),
          error && h('div', { style: { ...S.hint, color: BAD, marginTop: 4 } }, error),

          // 证书在但系统不认：把指纹摆出来让用户核验，核验之后由用户明确点确认才写根存储。
          // 拿不到指纹就不给按钮——无法核验的信任动作不该被一键点掉。
          setup?.certificate?.needsTrust && !setup.certificate.ok && h('div', { style: { ...S.warnBox, marginTop: 6 } },
            h('div', { style: { fontWeight: 600, marginBottom: 2 } }, '根证书还没被系统信任'),
            setup.certificate.rootThumbprint
              ? h('div', null,
                  h('div', { style: S.hint },
                    '这是本插件生成的自签根证书，只在本机有效。请按 Win+R 输入 certmgr.msc 打开「证书管理器 → 个人 → 证书」，找到「Connector Suite DSH Local Root CA」，核对它的 SHA-1 指纹与下面完全一致；一致后再写入当前用户的受信任根证书存储（不需要管理员权限）。'),
                  h('div', { style: { ...S.pre, marginTop: 4, userSelect: 'all', fontVariantNumeric: 'tabular-nums' } },
                    formatThumbprint(setup.certificate.rootThumbprint)),
                  !trustConfirm
                    ? h('div', { style: { marginTop: 6 } },
                        h('button', { style: S.btn, onClick: onTrustAsk, disabled: busy || running }, '我已核验指纹'))
                    : h('div', { style: { marginTop: 6 } },
                        h('div', { style: { ...S.hint, color: BAD } },
                          '确认把上面这个指纹的根证书写入「当前用户 → 受信任的根证书颁发机构」？写入后本机将信任由这张根证书签发的本地 HTTPS 证书。'),
                        h('div', { style: { display: 'flex', gap: 6, marginTop: 4, flexWrap: 'wrap' } },
                          h('button', { style: S.btnPrimary, onClick: onTrustRun, disabled: busy || running }, running ? '写入中…' : '确认信任'),
                          h('button', { style: S.btnGhost, onClick: onTrustCancel, disabled: busy || running }, '取消'))))
              : h('div', { style: S.hint },
                  '没拿到根证书指纹，无法在面板里核验，所以不给一键信任按钮。' + (setup.certificate.reason ? '原因：' + setup.certificate.reason + '。' : '') + '请按「执行结果」里的手工步骤处理。'),
            trustResult && h('div', { style: { ...S.hint, marginTop: 4, color: trustResult.ok ? OK : BAD } },
              trustResult.ok
                ? (trustResult.alreadyTrusted ? '这张根证书此前已经在根存储里，无需重复写入。' : '已写入当前用户根存储。')
                : '没写成：' + (trustResult.reason || '未知原因')),
            trustResult && Array.isArray(trustResult.manual) && trustResult.manual.length > 0 && h('ul', { style: S.manualList },
              trustResult.manual.map((m, i) => h('li', { key: 't' + i }, m)))),

          // 已全部到位：只留一个重新检查的入口，不摆按钮让人以为还有事要做。
          setup && setup.ready && !runResult && h('div', { style: { marginTop: 6 } },
            h('span', { style: S.badge }, '配置检查通过，宿主连接尚需验证')),

          setup && !setup.ready && !runResult && h('div', { style: { display: 'flex', gap: 6, marginTop: 6, flexWrap: 'wrap' } },
            h('button', { style: S.btn, onClick: onPreview, disabled: busy || running }, running ? '处理中…' : '先看看要改什么'),
            h('button', { style: S.btnPrimary, onClick: onRun, disabled: busy || running }, running ? '处理中…' : '一键配置')),

          // 预览：只说不做，让用户先知道要动哪些文件。
          preview && !runResult && h('div', { style: { marginTop: 8 } },
            h('div', { style: S.sectionLabel }, '预览（不会写入任何文件）'),
            (preview.steps || []).map((s, i) => h('div', { key: 'p' + i, style: S.stepRow },
              h('span', { style: S.stepName }, s.step),
              h('span', { style: S.stepNote }, s.note || (s.changed ? '会改动' : '无需改动')))),
            h('div', { style: { display: 'flex', gap: 6, marginTop: 6 } },
              h('button', { style: S.btnPrimary, onClick: onRun, disabled: running }, running ? '配置中…' : '确认执行'))),

          // 执行结果：分三段——做了什么、还剩什么要手工做、现在状态。
          runResult && h('div', { style: { marginTop: 8 } },
            h('div', { style: S.sectionLabel }, '执行结果'),
            (runResult.steps || []).map((s, i) => h('div', { key: 'r' + i, style: S.stepRow },
              h('span', { style: { ...S.dot, marginTop: 5, background: s.ok === false ? BAD : OK } }),
              h('span', { style: S.stepName }, s.step),
              h('span', { style: S.stepNote }, s.note || (s.changed ? '已改动' : '无需改动')))),
            (runResult.manual || []).length > 0 && h('div', { style: { marginTop: 6 } },
              h('div', { style: S.sectionLabel }, '还需要你手工做'),
              h('ul', { style: S.manualList },
                runResult.manual.map((m, i) => h('li', { key: 'm' + i }, m)))),
            // 失败不能只给一个红点：把监听重试和注册目标的原话摆出来，用户才知道下一步敲什么。
            runResult.httpsRetry && runResult.httpsRetry.ok === false && h('div', { style: { ...S.hint, color: BAD, marginTop: 4 } },
              'HTTPS 监听在进程内重试没成功：' + (runResult.httpsRetry.reason || '未知原因') + '。请重启插件或 DSH 后再点刷新。'),
            runResult.officeTargetWarning && runResult.officeTargetWarning.ready === false && h('div', { style: { ...S.hint, marginTop: 4 } },
              runResult.officeTargetWarning.message || 'Office HTTPS 监听还没就绪。'),
            runResult.wpsTargetWarning && runResult.wpsTargetWarning.ok === false && h('div', { style: { ...S.hint, marginTop: 4 } },
              runResult.wpsTargetWarning.message),
            runResult.summary && runResult.summary.ready
              ? h('div', { style: { marginTop: 6 } }, h('span', { style: S.badge }, '配置检查通过，宿主连接尚需验证'))
              : h('div', { style: { ...S.hint, marginTop: 6 } }, '配置还没全部到位，按上面的提示处理后再点刷新。'))));
    }

    // ---------- 面板 ----------
    function ConnectorPanel() {
      const [threadId, setThreadId] = useState(null);
      const [status, setStatus] = useState(null);
      const [documents, setDocuments] = useState([]);
      const [bindings, setBindings] = useState([]);
      const [identity, setIdentity] = useState(null);
      const currentThread = useRef(null);
      currentThread.current = threadId;
      const [busy, setBusy] = useState(false);
      const [error, setError] = useState('');
      const [toast, setToast] = useState(null);
      const toastTimer = useRef(null);

      // 一键配置：状态、预览结果、执行结果三样分开存，
      // 因为它们回答的是三个不同的问题（现在怎样 / 要改什么 / 改完怎样）。
      const [setup, setSetup] = useState(null);
      const [preview, setPreview] = useState(null);
      const [runResult, setRunResult] = useState(null);
      const [setupBusy, setSetupBusy] = useState(false);
      const [setupError, setSetupError] = useState('');
      // 信任根证书：两步——先让用户核验指纹，再由用户明确确认。中间态只存「用户已点核验」这个意图，
      // 指纹本身不复制一份（避免面板上显示的和回传的变成两份），回传时从 setup 里原样取。
      const [trustConfirm, setTrustConfirm] = useState(false);
      const [trustResult, setTrustResult] = useState(null);
      // null = 还没人点过，跟着「有没有事要做」走；点过之后固定成用户的选择，
      // 否则每次 refresh 都会把用户刚展开的详情又折回去。
      const [setupOpen, setSetupOpen] = useState(null);

      const toast2 = useCallback((msg, kind) => {
        setToast({ msg, kind });
        if (toastTimer.current) clearTimeout(toastTimer.current);
        toastTimer.current = setTimeout(() => setToast(null), 3200);
      }, []);
      useEffect(() => () => { if (toastTimer.current) clearTimeout(toastTimer.current); }, []);

      // sidebarRight.mounted 只是客户端当前对话的声明，不是服务端认证身份。
      useEffect(() => {
        let off = () => {};
        try {
          const mounted = panelBridge.mounted();
          if (mounted && typeof mounted.getSnapshot === 'function') {
            setThreadId(mounted.getSnapshot() || null);
            if (typeof mounted.subscribe === 'function') off = mounted.subscribe(() => setThreadId(mounted.getSnapshot() || null));
          }
        } catch (err) { diag({ mountedError: String(err && err.message || err) }); }
        return () => { try { off(); } catch (_) {} };
      }, []);

      const refresh = useCallback(async (tid) => {
        const id = tid === undefined ? threadId : tid;
        setBusy(true);
        setError('');
        setSetupError('');
        try {
          const st = await callPane('/pane/status');
          setStatus(st);
          if (id) {
            const list = await callPane('/pane/documents', { threadId: id });
            // 总览和当前对话的文档列表一起取：切换对话时两边要同时换过来。
            const overview = await callPane('/pane/bindings', { threadId: id }).catch(() => null);
            if (currentThread.current === id) {
              setDocuments(Array.isArray(list.documents) ? list.documents : []);
              setIdentity(list.identity || null);
              setBindings(Array.isArray(overview?.bindings) ? overview.bindings : []);
            }
          } else {
            setDocuments([]);
            setIdentity(null);
            setBindings([]);
          }
          // 配置检查和上面两项互不依赖，单独失败不该让文档列表也显示不出来。
          try {
            setSetup(await callPane('/pane/setup/check'));
            // 状态重取之后，证书可能已经就绪了；留着旧的确认态会让用户对着已解决的提示再点一次。
            setTrustConfirm(false);
          } catch (err) {
            setSetup(null);
            setSetupError(String(err && err.message || err));
          }
        } catch (err) {
          if (currentThread.current === id) {
            setDocuments([]);
            setIdentity(null);
            setBindings([]);
            setError(String(err && err.message || err));
          }
          diag({ refreshError: String(err && err.message || err).slice(0, 400) });
        }
        setBusy(false);
      }, [threadId]);

      useEffect(() => { setDocuments([]); setIdentity(null); refresh(threadId); }, [threadId, refresh]);
      // Session inventory changes when documents are closed or saved under a new
      // name. Refresh the panel periodically, but never stack slow pane requests.
      // 总览也要跟着刷：旧会话离线后，总览里的「已打开」和按钮走法都会变。
      useEffect(() => {
        let active = true;
        let inFlight = false;
        const timer = setInterval(async () => {
          if (!active || inFlight || !threadId) return;
          inFlight = true;
          try {
            const list = await callPane('/pane/documents', { threadId });
            if (active && currentThread.current === threadId) {
              setDocuments(Array.isArray(list.documents) ? list.documents : []);
              setIdentity(list.identity || null);
            }
            // 总览取不到不算失败，下一轮再试。
            const overview = await callPane('/pane/bindings', { threadId }).catch(() => null);
            if (active && currentThread.current === threadId && Array.isArray(overview?.bindings)) {
              setBindings(overview.bindings);
            }
          } catch (err) {
            if (active) diag({ documentsRefreshError: String(err && err.message || err).slice(0, 400) });
          } finally { inFlight = false; }
        }, 8000);
        return () => { active = false; clearInterval(timer); };
      }, [threadId, refresh]);

      const bind = async (sessionId, options) => {
        if (!threadId) { toast2('当前没有打开的对话，无法绑定', 'danger'); return; }
        toast2('正在绑定…', 'info');
        setBusy(true);
        try {
          const result = await callPane('/pane/bind', { threadId, sessionId, takeOver: Boolean(options && options.takeOver) });
          toast2('已绑定：' + (result.documentName || sessionId), 'ok');
          await refresh(threadId);
        } catch (err) {
          toast2('绑定失败：' + String(err && err.message || err), 'danger');
          setBusy(false);
        }
      };

      // 解绑：给了 sessionId 只解这一个文档，不给就全解。
      const unbind = async (sessionId, options) => {
        if (!threadId) return;
        toast2('正在解绑…', 'info');
        setBusy(true);
        try {
          await callPane('/pane/unbind', sessionId
            ? { threadId, sessionId, releaseOccupied: Boolean(options && options.releaseOccupied) }
            : (options && options.documentKey ? { threadId, documentKey: options.documentKey } : { threadId }));
          toast2(sessionId ? '已解绑这个文档' : '已解除全部绑定', 'ok');
          await refresh(threadId);
        } catch (err) {
          toast2('解绑失败：' + String(err && err.message || err), 'danger');
          setBusy(false);
        }
      };

      // 「打开着的文档」只列还没绑到当前对话的；绑到当前对话的挪到下面的「当前对话绑定总览」。
      const openDocuments = documents.filter((d) => d.claimedOwnership !== 'this-claimed-thread');
      const bridges = (status && status.bridges) || [];

      // 预览：后端 dryRun 只检查不写，拿到"将要做什么"给用户先看。
      const previewSetup = async () => {
        setSetupBusy(true);
        setSetupError('');
        try {
          const result = await callPane('/pane/setup/run', { dryRun: true }, EXECUTION_RESULT);
          setPreview(result);
        } catch (err) {
          setSetupError('预览失败：' + String(err && err.message || err));
        }
        setSetupBusy(false);
      };

      // 真正执行。成功后用后端带回来的最新状态刷新，不让界面和实际不一致。
      const runSetupNow = async () => {
        setSetupBusy(true);
        setSetupError('');
        try {
          // 有步骤没成时结果里带着失败原因和手工命令，必须原样落到界面上，不能当接口错误吞掉。
          const result = await callPane('/pane/setup/run', {}, EXECUTION_RESULT);
          setRunResult(result);
          setPreview(null);
          // 重新配过之后证书状态可能变了，旧的信任确认态不能再留着让人对着过期指纹点确认。
          setTrustConfirm(false);
          setTrustResult(null);
          if (result.summary) setSetup(result.summary);
          toast2(result.ok ? '配置已执行' : '配置有步骤没成功', result.ok ? 'ok' : 'danger');
        } catch (err) {
          setSetupError('配置失败：' + String(err && err.message || err));
        }
        setSetupBusy(false);
      };

      // 信任根证书。指纹从当前状态里原样取，不在这里再拼一次：
      // 面板上给用户看的和提交给后端的必须是同一个值，中间多一层处理就可能对不上。
      const trustRootCertNow = async () => {
        const thumbprint = setup?.certificate?.rootThumbprint;
        if (!thumbprint) {
          setSetupError('没拿到根证书指纹，无法执行信任动作。请按「执行结果」里的手工步骤处理。');
          setTrustConfirm(false);
          return;
        }
        setSetupBusy(true);
        setSetupError('');
        try {
          // 没写成时结果里的 reason / manual 就是用户要看的具体原因，同样不能当接口错误吞掉。
          const result = await callPane('/pane/setup/trust', { thumbprint }, EXECUTION_RESULT);
          setTrustResult(result);
          setTrustConfirm(false);
          // 后端在信任之后重新检查并返回最新状态（含重试 HTTPS 监听的结果），直接接着用。
          if (result.summary) setSetup(result.summary);
          toast2(result.ok ? '根证书已写入受信任存储' : '根证书没写成', result.ok ? 'ok' : 'danger');
        } catch (err) {
          setSetupError('信任根证书失败：' + String(err && err.message || err));
          setTrustConfirm(false);
        }
        setSetupBusy(false);
      };

      // 没人手动点过时：正在预览、出错、或还没跑过配置且没配好，就展开（按钮和提示得看得见）；
      // 跑过配置或已经全好，就折成一行，只留后台程序的运行状态。
      // 折起来也不能让人误以为「全好了」，所以摘要文字由 SetupCard 自己算，这里只给布尔值。
      const setupNeedsAction = Boolean(preview)
        || Boolean(setupError)
        || Boolean(setup && !setup.ready && !runResult)
        // 证书在但没被信任：核验指纹的入口不能被折起来，否则用户看不到还差这一步。
        || Boolean(setup?.certificate?.needsTrust && !setup.certificate.ok);
      const setupExpanded = setupOpen === null ? setupNeedsAction : setupOpen;

      return h('div', { style: S.root },
        toast && h('div', { style: { ...S.toast, background: toast.kind === 'danger' ? BAD : OK } }, toast.msg),

        h('div', { style: S.head },
          h('span', { style: S.title }, '连接器'),
          // 版本号来自后端 /pane/status（同一个 package.json 的 version），不是前端写死的。
          status && status.version && h('span', { style: S.version }, 'v' + status.version),
          h('span', { style: { flex: 1 } }),
          h('button', {
            style: S.iconBtn, onClick: () => refresh(), disabled: busy,
            title: busy ? '刷新中…' : '刷新',
            'aria-label': '刷新',
          }, h('svg', {
            width: 14, height: 14, viewBox: '0 0 24 24', fill: 'none',
            stroke: 'currentColor', strokeWidth: 2, strokeLinecap: 'round', strokeLinejoin: 'round',
          }, h('path', { d: 'M20 11a8 8 0 1 0-2.3 6' }), h('path', { d: 'M20 4v7h-7' })))),

        error && h('div', { style: S.errorBox },
          h('div', { style: { fontWeight: 600, marginBottom: 2 } }, '出错了'),
          h('div', { style: { fontSize: 12 } }, error)),

        !threadId && h('div', { style: S.warnBox },
          h('div', { style: { fontWeight: 600, marginBottom: 2 } }, '当前没有打开的对话'),
          h('div', { style: S.hint }, '绑定是「某个对话 ↔ 某个文档」的关系。请先打开或新建一个对话，再回来绑定文档。')),

        h('div', { style: S.section },
          h('div', { style: S.sectionLabel }, '后台程序'),
          bridges.length === 0 && h('div', { style: S.hint }, busy ? '正在检查…' : '尚未取得状态'),
          h('div', { style: S.bridgeRow },
            bridges.map((b) => h('span', { key: b.id, style: S.bridgeItem, title: b.reachable ? b.url : (b.error || '没连上') },
              h('span', { style: { ...S.dot, background: b.reachable ? OK : BAD } }),
              b.label,
              h('span', { style: S.hint }, b.reachable ? '正常' : '没连上')))),
          status && status.fixedPortError && h('div', { style: { ...S.hint, marginTop: 4 } }, '固定端口异常：' + status.fixedPortError)),

        h(SetupCard, {
          setup, busy, running: setupBusy, preview, runResult, error: setupError,
          onPreview: previewSetup, onRun: runSetupNow,
          trustConfirm, trustResult,
          onTrustAsk: () => setTrustConfirm(true),
          onTrustCancel: () => setTrustConfirm(false),
          onTrustRun: trustRootCertNow,
          open: setupExpanded, onToggle: () => setSetupOpen(!setupExpanded),
        }),

        threadId && h('div', { style: S.section },
          h('div', { style: S.sectionLabel }, '当前对话'),
          identity ? h('div', null,
            h('div', { style: { ...S.statRow, padding: 0 } },
              h('span', { style: S.statName }, '项目'),
              h('span', { style: { ...S.statNote, color: 'inherit' } }, identity.projectName || identity.projectId || '未知')),
            h('div', { style: { ...S.statRow, padding: 0 } },
              h('span', { style: S.statName }, '对话'),
              h('span', { style: { ...S.statNote, color: 'inherit' } }, identity.threadTitle || identity.threadId || '未知')))
            : h('div', { style: S.hint }, '尚未取得项目与对话信息。')),

        h('div', { style: S.section },
          h('div', { style: S.sectionLabel }, '打开着的文档'),
          openDocuments.length === 0 && h('div', { style: S.hint },
            threadId ? '此刻没有打开着的未绑定文档。已绑定到当前对话的文档在下方「当前对话绑定总览」里。' : '打开对话后才会列出文档。'),
          openDocuments.map((d) => {
            const statusTag = d.claimedOwnership === 'other-thread'
              ? h('span', { style: S.badgeWarn, title: d.ownerThreadLabel ? '绑定在对话：' + d.ownerThreadLabel : '' },
                  '绑定在：' + (d.ownerThreadLabel || '其他对话'))
              : h('span', { style: S.tag },
                  d.claimedOwnership === 'legacy' ? '旧绑定'
                    : d.claimedOwnership === 'invalid-document' ? '文档身份无效'
                      : d.claimedOwnership === 'unbound' ? '未绑定' : '状态未知');
            let action = null;
            if (d.claimedOwnership === 'unbound') {
              action = h('button', { style: S.btnPrimary, onClick: () => bind(d.sessionId), disabled: busy || !threadId }, '绑定');
            } else if (d.claimedOwnership === 'legacy') {
              // 旧规则下留下的记录，认不出原来属于哪个对话。让用户明确点一下，用当前对话重新绑定。
              action = h('button', {
                style: S.btn, disabled: busy || !threadId,
                title: '这条绑定是旧规则下留下的，无法确认原来属于哪个对话。点击后用当前对话重新绑定这个文档',
                onClick: () => bind(d.sessionId, { takeOver: true }),
              }, '重新绑定');
            } else if (d.claimedOwnership === 'other-thread') {
              action = h('span', { style: { display: 'flex', gap: 6, marginLeft: 'auto' } },
                h('button', {
                  style: S.btnGhost, disabled: busy || !threadId, title: '解除那个对话对这个文档的绑定，文档变为未绑定',
                  onClick: () => unbind(d.sessionId, { releaseOccupied: true }),
                }, '解绑'),
                h('button', {
                  style: S.btn, disabled: busy || !threadId, title: '解除原对话的绑定，并把这个文档绑定到当前对话',
                  onClick: () => bind(d.sessionId, { takeOver: true }),
                }, '改绑到这里'));
            }
            return h('div', { key: d.sessionId, style: S.row },
              h('span', { style: S.tag }, d.hostLabel || hostLabel(d.host)),
              h('span', { style: S.docName, title: d.documentKey || d.documentName || '' }, d.documentName || '（未命名）'),
              statusTag,
              action);
          })),

        h('div', { style: { ...S.hint, marginTop: 6 } },
          '绑定后，在这个对话里直接说「读一下 A1 到 B10」就能操作文档。'),

        // 当前对话的绑定总览：当前对话绑定过的全部文档，含已经关闭的。
        threadId && h('div', { style: S.section },
          h('div', { style: S.sectionLabel }, '当前对话绑定总览'),
          bindings.length === 0 && h('div', { style: S.hint }, '当前对话还没有绑定任何文档。'),
          bindings.map((b) => h('div', { key: b.host + ':' + b.documentKey, style: S.row },
            h('span', { style: S.tag }, b.hostLabel || hostLabel(b.host)),
            h('span', { style: S.docName, title: b.documentKey || '' }, b.documentName || b.documentKey || '（未知文档）'),
            h('span', { style: b.online ? S.badge : S.tag }, b.online ? '已打开' : '未打开'),
            // 打开着的文档按会话解绑；已经关闭的文档没有会话，按文档身份删掉当前对话的绑定记录。
            b.sessionId
              ? h('button', { style: S.btnGhost, onClick: () => unbind(b.sessionId), disabled: busy || !threadId, title: '解除这个文档与当前对话的绑定' }, '解绑')
              : h('button', { style: S.btnGhost, onClick: () => unbind(null, { documentKey: b.documentKey }), disabled: busy || !threadId, title: '文档没有打开，点击后删除当前对话对这个文档的绑定记录' }, '解绑')))),

        // 绑了两个以上才需要「全部解绑」；只有一个时逐行解绑就够了。
        bindings.filter((b) => b.sessionId).length > 1
          ? h('div', { style: { marginTop: 6 } }, h('button', { style: S.btn, onClick: () => unbind(), disabled: busy }, '全部解绑'))
          : null);
    }

    // apply() 把取当前对话身份的能力塞进来，面板组件自己拿不到 ctx。
    const panelBridge = { mounted: () => null };

    // ---------- 客户端入口 ----------
    const inject = ['slots', 'locale', 'layout', 'sidebarRight'];

    function apply(ctx) {
      const reg = { version: 'v1', inject: inject.slice() };
      try {
        panelBridge.mounted = () => {
          const sr = (ctx && ctx.sidebarRight) || (typeof ctx.get === 'function' ? ctx.get('sidebarRight') : null);
          return sr && sr.mounted ? sr.mounted : null;
        };
        reg.mounted = 'ok';
      } catch (err) { reg.mounted = 'ERR ' + String(err && err.message || err); }

      let t = () => '连接器';
      try {
        ctx.effect(() => ctx.locale.register(NS, { zh: { panel: '连接器' }, en: { panel: 'Connector' } }));
        t = ctx.locale.bind(NS);
      } catch (err) { t = () => '连接器'; }

      const PanelSafe = (props) => h(ErrorBoundary, null, h(ConnectorPanel, props));

      // 右侧栏页签：跟随当前对话显示，绑定关系天然按对话隔离。
      try {
        ctx.inject(['sidebarRightTabs'], (scope) => {
          scope.effect(() => scope.sidebarRightTabs.register({
            id: TAB_ID, kind: 'connector-suite', title: () => t('panel'),
            guide: [{ id: 'open', order: 90, title: () => t('panel') }],
          }), 'connector-suite.right.type');
          scope.effect(() => scope.slots.inject('sidebar.right.pane.tab', () => scope.slots.register({
            name: 'sidebar.right.pane.tab', key: TAB_ID,
          }, PanelSafe)), 'connector-suite.right.body');
        });
        reg.rightTab = 'ok';
      } catch (err) { reg.rightTab = 'ERR ' + String(err && err.message || err); }

      // 主面板页面：侧栏图标点了要能打开它。
      // layout.selectPanel(panelId) 会先检查 main 槽里有没有这个 key，没有就抛
      // `main panel "xxx" is not registered`，图标点了等于没点。这就是之前看不到界面的原因。
      try {
        ctx.slots.inject('main', () => ctx.slots.register({
          name: 'main', key: PANEL_ID, locale: NS,
        }, PanelSafe));
        reg.main = 'ok';
      } catch (err) { reg.main = 'ERR ' + String(err && err.message || err); }

      // 面板启动格子：入口图标，和「个人工作台」同一排。
      try {
        ctx.slots.inject('sidebar.panellist', () => ctx.slots.register({
          name: 'sidebar.panellist', id: PANEL_ID, order: 90, label: () => t('panel'), locale: NS,
        }, PanelIcon));
        reg.panellist = 'ok';
      } catch (err) { reg.panellist = 'ERR ' + String(err && err.message || err); }

      // 自检：确认点击图标这条路真的能走通，不等用户点了才发现。
      try {
        const registered = ctx.slots.entries('main').some((entry) => entry.options && entry.options.key === PANEL_ID);
        reg.mainRegistered = registered;
        if (!registered) reg.mainCheck = 'main 槽里没找到 ' + PANEL_ID;
      } catch (err) { reg.mainCheck = 'ERR ' + String(err && err.message || err); }

      diag({ apply: reg });

      // 全局错误兜底：面板没了但没有任何提示是最难查的情况。
      try {
        if (typeof window !== 'undefined' && !window.__csDiagHooked) {
          window.__csDiagHooked = true;
          window.addEventListener('error', (ev) => {
            diag({ windowError: String(ev && ev.message || '').slice(0, 500), file: String(ev && ev.filename || '').slice(-120), line: ev && ev.lineno });
          });
          window.addEventListener('unhandledrejection', (ev) => {
            const r = ev && ev.reason;
            diag({ rejection: String(r && (r.stack || r.message) || r).slice(0, 500) });
          });
        }
      } catch (_) {}
    }

    const module = { exports: {} }, exports = module.exports;
    exports.apply = apply;
    exports.inject = inject;
    return module.exports;
  },
});
