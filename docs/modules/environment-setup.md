# 环境准备接入

`src/setup-host.ts` 从 DSH boot 提供的 `dshHomePath()` 和 `pluginPackages.resolution` 读取当前 Host 的 home 与 profile。profile 必须是该 home 的 `profiles` 目录的直接子目录，名称用于与 CLI 的 profile 参数对齐。缺少可信的 boot 身份时保留未指定状态。部署类型保持 `unknown`；profile 名为 `desktop` 本身不构成 Desktop 运行时来源证明。

`src/setup-remote.ts` 在已存在的 Typert registry 中注册 `docioSetup` 服务。六个端点均接收名为 `request` 的对象：`inspect({})`、`plan({selection})`、`start({requestId,planId})`、`status({jobId?})`、`cancel({jobId})`、`verify({})`。`selection` 分别指定 Python 和 uv，每项为 `{kind:'candidate',id}`、`{kind:'explicit',path}` 或 `{kind:'managed'}`。显式路径是 Host 上的绝对路径。请求逐层拒绝额外字段；profile、可执行参数和下载 URL 不属于该协议。

每次管理调用要求 `ctx.invocation.peer.principal.kind` 为 `owner`，身份由 Host 创建 Peer 时固定。Gateway 的访问策略先于方法执行，服务内部的 owner 检查进一步限制环境管理。接口通过 `ctx.typert.register()` 注册固定的调用描述符，参数名固定为 `request`；生产压缩后的调用不依赖函数源码反射。观察请求的信号仅影响客户端请求，管理器作业生命周期由 Host 持有。

`src/client.js` 使用 DSH 原生 `window.__ModuleLoader__.load`，从 Host 获取 React。`plugins.bundle.activation` 提供一次启用引导；环境已就绪时关闭引导。`plugins.bundle.config` 保留长期状态与准备入口，详情 actions 和 badge 按包名限制展示范围。页面显示 Host 部署、Node 来源、候选运行时来源、版本和用途，路径与身份放在可展开详情中。当前 Host 适配器从 boot 信息解析 home/profile，但没有可信 Desktop runtime bridge 时部署标记保持 `unknown`；浏览器端不推断或探测 Desktop 专属路径。

用户先选择来源并生成计划。计划显示资源来源、动作、下载量可用性、写入目录和有效期。点击确认后调用 `start`。同一计划的启动重试保留相同 requestId。页面显示原始 DOC 的 Python 能力。创建和复用环境时，Host 验证锁定依赖、合成 DOC 的正文与原件绑定，再提交 profile 绑定。

原始 DOC 的读取和字段证据请求检查该能力状态。DOCX 的正文、嵌入对象及静态图片预览由 Node 工作线程读取。PPTX 结构、PDF 原生文字与页图及 XLSX 工作簿也由 Node 检查，相关诊断见 [初始化与 CLI](initialization.md#doctor)。原始 DOC 在缺少可用绑定时返回插件详情的环境准备入口。

作业状态每次间隔至少 1.5 秒轮询，连续失败三次或观察达到两小时后停止并提示刷新。面板卸载只中止观察，不调用取消。显式取消调用 Host 的 `cancel`；提交阶段禁用取消按钮。终态作业会重新读取环境事实。当前实现范围包括 Host 侧 `docioSetup` 管理端点及临时 DSH Web profile 上的 activation/status/plan 路径；Desktop 安装与启用旅程、UI 中 start/reload 操作尚未验证。
