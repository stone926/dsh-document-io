window.__ModuleLoader__.load({
  id: 'dsh-document-io',
  factory(require) {
    const React = require('react')
    const { createElement: h, useEffect, useRef, useState } = React
    const PACKAGE = 'dsh-document-io'
    const terminal = new Set(['succeeded', 'cancelled', 'failed', 'interrupted'])
    const phaseLabels = {
      planned: '已规划', 'acquiring-tool': '获取工具与解释器', 'creating-environment': '创建私有环境',
      'installing-dependencies': '安装生产依赖', verifying: '验证能力', committing: '提交绑定',
      succeeded: '准备完成', cancelling: '正在取消', cancelled: '已取消', failed: '准备失败', interrupted: '作业中断',
    }
    const stateLabels = { missing: '尚未准备', 'needs-choice': '需要选择来源', preparing: '正在准备', ready: '已就绪', 'repair-required': '需要修复' }
    const capabilities = { word: '旧式 DOC、Word 嵌入对象和 BMP/WMF/EMF 预览', workbook: '旧式 XLS 工作簿', structured: '演示文稿结构与旧式 PPT' }
    function active(job) { return Boolean(job && !terminal.has(job.phase)) }
    function bytes(value) { return Number.isFinite(value) ? `${(value / 1048576).toFixed(1)} MiB` : '总下载量由上游安装器确定' }
    function selectionFromDraft(kind, id, path) {
      if (kind === 'explicit') return { kind, path: path.trim() }
      if (kind === 'managed') return { kind }
      return { kind: 'candidate', id }
    }
    function createRpc(connection) {
      return async (method, request = {}, signal) => {
        const result = await connection.rpc.call('/api', `docioSetup/${method}`, { args: { request } }, signal)
        if (!result.ok) throw Object.assign(new Error(result.error.message), { code: result.error.code })
        return result.value
      }
    }
    function observeJob({ rpc, onJob, onError, jobId, schedule = setTimeout, unschedule = clearTimeout, maxPolls = 4800 }) {
      const controller = new AbortController()
      let timer, count = 0, errors = 0, stopped = false
      async function poll() {
        if (stopped) return
        try {
          const job = await rpc('status', jobId ? { jobId } : {}, controller.signal)
          if (stopped) return
          errors = 0; onJob(job)
          if (!active(job)) return
        } catch (error) {
          if (stopped || controller.signal.aborted) return
          errors += 1
          if (errors >= 3) { onError(error); return }
        }
        count += 1
        if (count >= maxPolls) { onError(new Error('观察已暂停，请点击刷新继续查看 Host 作业。')); return }
        timer = schedule(poll, Math.min(1500 * 2 ** errors, 6000))
      }
      poll()
      return () => { stopped = true; controller.abort(); unschedule(timer) }
    }
    function runtimeTitle(runtime) {
      return [runtime.origin || 'unknown', runtime.version || '版本未知', runtime.role || runtime.kind || 'runtime'].join(' · ')
    }
    function RuntimeDetails({ runtime }) {
      if (!runtime) return null
      return h('details', null, h('summary', null, '路径与身份'), h('dl', null,
        ...['executable', 'realPath', 'owner', 'discoveredBy', 'architecture', 'distribution', 'compatible', 'requiresChoice', 'reason', 'id'].filter(key => runtime[key] !== undefined).flatMap(key => [
          h('dt', { key: `${key}-name` }, key), h('dd', { key }, String(runtime[key])),
        ])))
    }
    function RuntimeChoice({ label, candidates, kind, id, path, onKind, onId, onPath, disabled }) {
      const current = candidates.find(candidate => candidate.id === id)
      return h('fieldset', { disabled, className: 'docio-runtime' }, h('legend', null, label),
        h('label', null, '来源选择', h('select', { value: kind, onChange: event => onKind(event.target.value) },
          h('option', { value: 'candidate' }, '选择 Host 已发现的运行时'), h('option', { value: 'explicit' }, '提交 Host 上的解释器路径'), h('option', { value: 'managed' }, '从上游下载到 docio 私有目录'))),
        kind === 'candidate' && h(React.Fragment, null,
          h('select', { 'aria-label': `${label}候选`, value: id, onChange: event => onId(event.target.value) },
            h('option', { value: '' }, '请选择来源'), ...candidates.map(candidate => h('option', { key: candidate.id, value: candidate.id, disabled: candidate.compatible === false }, `${runtimeTitle(candidate)}${candidate.reason ? ` · ${candidate.reason}` : ''}`))),
          current && h(RuntimeDetails, { runtime: current })),
        kind === 'explicit' && h('label', null, 'Host 绝对路径', h('input', { value: path, onChange: event => onPath(event.target.value), placeholder: '运行 DSH Host 的机器上的绝对路径', autoComplete: 'off' })),
        kind === 'managed' && h('p', null, '先生成计划，确认下载动作后再点击开始准备。'))
    }
    function Plan({ plan, disabled, onStart }) {
      return h('section', { className: 'docio-plan', 'data-docio': 'plan' }, h('h4', null, '准备计划'),
        h('p', null, `目标 profile：${plan.profile}；下载量：${bytes(plan.downloadBytes)}`),
        h('ul', null, ...plan.actions.map((action, index) => h('li', { key: index }, action.description))),
        h('p', null, `Python 包来源：${plan.sources.pythonPackages}`), h('p', null, `工具来源：${plan.sources.tools}`),
        h('details', null, h('summary', null, '写入目录与计划身份'), h('p', null, `计划：${plan.id}；有效期至：${plan.expiresAt}`),
          h('ul', null, ...plan.writes.map(path => h('li', { key: path }, h('code', null, path))))),
        h('button', { type: 'button', disabled, onClick: onStart, 'data-docio': 'start' }, '确认计划并开始准备'))
    }
    function Job({ job, busy, onCancel }) {
      if (!job) return null
      return h('section', { 'data-docio': 'job', 'aria-live': 'polite' }, h('h4', null, 'Host 准备作业'),
        h('p', null, phaseLabels[job.phase] || job.phase),
        job.progress && h('p', null, job.progress.totalBytes ? `${bytes(job.progress.bytes)} / ${bytes(job.progress.totalBytes)}` : `已下载 ${bytes(job.progress.bytes)}`),
        job.error && h('p', { role: 'alert' }, `${job.error.code}：${job.error.message}`),
        h('details', null, h('summary', null, '作业身份'), h('p', null, `作业：${job.id}；profile：${job.profile}；更新时间：${job.updatedAt}`)),
        active(job) && h('button', { type: 'button', disabled: busy || job.phase === 'cancelling' || job.phase === 'committing', onClick: onCancel }, '取消准备'))
    }
    function SetupPanel({ rpc }) {
      const [inspection, setInspection] = useState(null), [plan, setPlan] = useState(null), [job, setJob] = useState(null)
      const [pythonKind, setPythonKind] = useState('candidate'), [uvKind, setUvKind] = useState('candidate')
      const [pythonId, setPythonId] = useState(''), [uvId, setUvId] = useState('')
      const [pythonPath, setPythonPath] = useState(''), [uvPath, setUvPath] = useState('')
      const [busy, setBusy] = useState(false), [error, setError] = useState(''), [observation, setObservation] = useState(0)
      const alive = useRef(true), request = useRef(null), startAttempt = useRef(null)
      async function operation(action) {
        request.current?.abort()
        const controller = new AbortController(); request.current = controller
        setBusy(true); setError('')
        try { await action(controller.signal) }
        catch (failure) { if (alive.current && !controller.signal.aborted) setError(failure.message || String(failure)) }
        finally { if (alive.current && !controller.signal.aborted) setBusy(false) }
      }
      function accept(value) {
        if (!alive.current) return
        setInspection(value); setJob(value.lastJob || null)
      }
      function refresh() { return operation(async signal => { accept(await rpc('inspect', {}, signal)); setObservation(value => value + 1) }) }
      useEffect(() => { alive.current = true; refresh(); return () => { alive.current = false; request.current?.abort() } }, [])
      useEffect(() => {
        if (!active(job)) return
        return observeJob({ rpc, jobId: job.id, onJob: value => {
          setJob(value)
          if (value && terminal.has(value.phase)) rpc('inspect', {}).then(accept).catch(failure => { if (alive.current) setError(failure.message) })
        }, onError: failure => setError(failure.message) })
      }, [job?.id, active(job), observation])
      function changed(setter) { return value => { setter(value); setPlan(null); startAttempt.current = null } }
      function calculate() {
        setPlan(null); startAttempt.current = null
        return operation(async signal => {
          const value = await rpc('plan', { selection: {
            python: selectionFromDraft(pythonKind, pythonId, pythonPath), uv: selectionFromDraft(uvKind, uvId, uvPath),
          } }, signal)
          if (alive.current) setPlan(value)
        })
      }
      function start() {
        if (!plan) return
        if (startAttempt.current?.planId !== plan.id) startAttempt.current = { requestId: crypto.randomUUID(), planId: plan.id }
        return operation(async signal => { const value = await rpc('start', startAttempt.current, signal); if (alive.current) { setJob(value); setObservation(value => value + 1) } })
      }
      const working = busy || active(job)
      return h('section', { className: 'docio-setup', 'data-docio': 'setup' }, h('h3', null, '文档功能环境'),
        h('p', null, '准备操作在 DSH Host 所在机器执行。关闭页面只停止观察；显式取消才会停止 Host 作业。'),
        inspection ? h(React.Fragment, null,
          h('dl', null, h('dt', null, 'Profile'), h('dd', null, inspection.profile || '身份不可用'),
            h('dt', null, '部署'), h('dd', null, inspection.host.deployment), h('dt', null, 'Host Node'), h('dd', null, runtimeTitle(inspection.host.node)),
            h('dt', null, '环境'), h('dd', null, stateLabels[inspection.environment.state] || inspection.environment.state),
            h('dt', null, '私有环境占用空间'), h('dd', null, Number.isFinite(inspection.storage?.bytes) ? bytes(inspection.storage.bytes) : '未知')),
          inspection.environment.reason && h('p', null, inspection.environment.reason),
          h(RuntimeDetails, { runtime: inspection.host.node }),
          h('p', null, inspection.host.desktopAvailability),
          h('ul', null, ...Object.entries(inspection.capabilities).map(([key, value]) => h('li', { key }, `${capabilities[key] || key}：${value.ready ? '可用' : value.reason || '未准备'}`))),
          inspection.binding && h('details', null, h('summary', null, '当前私有环境'), h('p', null, `代次：${inspection.binding.generation}`),
            h('code', null, inspection.binding.pythonExecutable), h('p', null, `基础 Python：${runtimeTitle(inspection.binding.base)}`), h(RuntimeDetails, { runtime: inspection.binding.base })),
          h(RuntimeChoice, { label: '基础 Python', candidates: inspection.candidates.python, kind: pythonKind, id: pythonId, path: pythonPath,
            onKind: changed(setPythonKind), onId: changed(setPythonId), onPath: changed(setPythonPath), disabled: working }),
          h(RuntimeChoice, { label: 'uv 安装工具', candidates: inspection.candidates.uv, kind: uvKind, id: uvId, path: uvPath,
            onKind: changed(setUvKind), onId: changed(setUvId), onPath: changed(setUvPath), disabled: working }),
          h('div', { className: 'docio-actions' }, h('button', { type: 'button', disabled: working, onClick: calculate, 'data-docio': 'plan-button' }, '生成准备计划'),
            h('button', { type: 'button', disabled: working, onClick: () => operation(async signal => accept(await rpc('verify', {}, signal))) }, '重新验证')),
          plan && h(Plan, { plan, disabled: working, onStart: start }),
          inspection.diagnostics.length > 0 && h('details', null, h('summary', null, '有限诊断'), h('ul', null, ...inspection.diagnostics.map((message, index) => h('li', { key: index }, message))))) : h('p', { role: 'status' }, '正在读取 Host 环境…'),
        h(Job, { job, busy, onCancel: () => operation(async signal => { const value = await rpc('cancel', { jobId: job.id }, signal); if (alive.current) setJob(value) }) }),
        error && h('p', { role: 'alert' }, error),
        h('button', { type: 'button', disabled: busy, onClick: refresh }, '刷新状态'))
    }
    function Activation({ rpc, onDismiss, onOpenDetails }) {
      const [inspection, setInspection] = useState(null), [error, setError] = useState('')
      useEffect(() => {
        const controller = new AbortController()
        rpc('inspect', {}, controller.signal).then(value => {
          if (controller.signal.aborted) return
          if (value.environment.state === 'ready') onDismiss()
          else setInspection(value)
        }).catch(failure => { if (!controller.signal.aborted) setError(failure.message) })
        return () => controller.abort()
      }, [])
      if (!inspection && !error) return null
      return h('section', { className: 'docio-setup', 'data-docio': 'activation' }, h('h3', null, '准备文档的 Python 扩展功能'),
        h('p', null, 'DOCX 正文、Office Math 公式和 EQ 域可直接读取。旧式 Office 文件、演示稿结构、Word 嵌入对象及部分图片预览需要准备 Python 环境。'),
        error && h('p', { role: 'alert' }, error), h('div', { className: 'docio-actions' },
          h('button', { type: 'button', onClick: onOpenDetails }, '准备文档功能 / 选择现有解释器'), h('button', { type: 'button', onClick: onDismiss }, '稍后')))
    }
    function relevant(subject) { return (subject?.kind === 'bundle' || subject?.kind === 'row') && subject.pkg.name === PACKAGE }
    function DetailBadge({ subject, rpc }) {
      const [state, setState] = useState('')
      useEffect(() => {
        if (!relevant(subject)) return
        const controller = new AbortController()
        rpc('inspect', {}, controller.signal).then(value => { if (!controller.signal.aborted) setState(stateLabels[value.environment.state] || value.environment.state) }).catch(() => { if (!controller.signal.aborted) setState('环境状态不可用') })
        return () => controller.abort()
      }, [subject?.pkg?.name])
      return relevant(subject) && state ? h('span', { className: 'docio-badge' }, state) : null
    }
    function DetailActions({ subject, open }) {
      return relevant(subject) ? h('button', { type: 'button', onClick: open }, '文档环境准备') : null
    }
    function apply(ctx) {
      const rpc = createRpc(ctx.connection)
      ctx.effect(() => {
        const style = document.createElement('style'); style.dataset.pluginCss = PACKAGE
        style.textContent = `.docio-setup{font:inherit;color:inherit;max-width:760px;line-height:1.6;-webkit-app-region:no-drag}.docio-setup h3,.docio-setup h4{margin:18px 0 10px}.docio-setup dl{display:grid;grid-template-columns:max-content 1fr;gap:6px 14px}.docio-setup dd{margin:0;overflow-wrap:anywhere}.docio-setup details{margin:10px 0}.docio-setup summary{cursor:pointer}.docio-setup code{overflow-wrap:anywhere;white-space:pre-wrap}.docio-runtime{border:1px solid var(--dsw-alias-border-l3,#ddd);border-radius:8px;padding:14px;margin:18px 0}.docio-runtime label{display:grid;gap:8px}.docio-setup select,.docio-setup input{display:block;box-sizing:border-box;width:100%;margin:8px 0;padding:9px;border:1px solid var(--dsw-alias-border-l3,#ddd);border-radius:6px;background:var(--dsw-alias-bg-layer-2,#fff);color:inherit;font:inherit}.docio-setup button{font:inherit;cursor:pointer;padding:8px 12px;border:1px solid var(--dsw-alias-border-l3,#ddd);border-radius:6px;background:var(--dsw-alias-bg-layer-3,#eee);color:inherit}.docio-setup button:disabled{cursor:default;opacity:.5}.docio-actions{display:flex;gap:8px;flex-wrap:wrap}.docio-plan{border:1px solid var(--dsw-alias-border-l3,#ddd);border-radius:8px;padding:16px;margin:18px 0}.docio-setup [role=alert]{color:var(--dsw-alias-state-error-primary,#b33)}.docio-badge{font-size:12px;padding:2px 6px;border-radius:4px;background:var(--dsw-alias-bg-layer-3,#eee)}.docio-setup :focus-visible{outline:2px solid var(--dsw-alias-state-business-primary,#4285f4);outline-offset:2px}`
        document.head.appendChild(style); return () => style.remove()
      })
      for (const [slot, component] of [['plugins.bundle.activation', Activation], ['plugins.bundle.config', SetupPanel]]) {
        ctx.slots.inject(slot, () => ctx.slots.register({ name: slot, key: PACKAGE, inject: () => ({ rpc }) }, component))
      }
      ctx.slots.inject('plugins.detail.badge', () => ctx.slots.register({ name: 'plugins.detail.badge', id: 'docio-environment', inject: () => ({ rpc }) }, DetailBadge))
      ctx.slots.inject('plugins.detail.actions', () => ctx.slots.register({ name: 'plugins.detail.actions', id: 'docio-environment', inject: () => ({ open: () => ctx.pluginNavigation.openBundle(PACKAGE) }) }, DetailActions))
    }
    return { inject: ['slots', 'connection', 'pluginNavigation'], apply, active, selectionFromDraft, createRpc, observeJob, SetupPanel, Activation, Plan }
  },
})
