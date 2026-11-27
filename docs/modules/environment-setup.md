# 环境准备接入

`src/setup-host.ts` 从 DSH boot 提供的 `dshHomePath()` 和 `pluginPackages.resolution` 读取当前 Host 的 home 与 profile。profile 必须是该 home 的 `profiles` 目录的直接子目录，名称用于与 CLI 的 profile 参数对齐。缺少可信的 boot 身份时保留未指定状态。部署类型保持 `unknown`；profile 名为 `desktop` 本身不构成 Desktop 运行时来源证明。

`src/setup-remote.ts` 在已存在的 Typert registry 中注册 `docioSetup` 服务。六个端点均接收名为 `request` 的对象：`inspect({})`、`plan({selection})`、`start({requestId,planId})`、`status({jobId?})`、`cancel({jobId})`、`verify({})`。`selection` 分别指定 Python 和 uv，每项为 `{kind:'candidate',id}`、`{kind:'explicit',path}` 或 `{kind:'managed'}`。显式路径是 Host 上的绝对路径。请求逐层拒绝额外字段；profile、可执行参数和下载 URL 不属于该协议。

每次管理调用要求 `ctx.invocation.peer.principal.kind` 为 `owner`，身份由 Host 创建 Peer 时固定。Gateway 的访问策略先于方法执行，服务内部的 owner 检查进一步限制环境管理。接口通过 `ctx.typert.register()` 注册固定的调用描述符，参数名固定为 `request`；生产压缩后的调用不依赖函数源码反射。观察请求的信号仅影响客户端请求，管理器作业生命周期由 Host 持有。

`src/client.js` 使用 DSH 原生 `window.__ModuleLoader__.load`，从 Host 获取 React。`plugins.bundle.activation` 提供一次启用引导；环境已就绪时关闭引导。`plugins.bundle.config` 保留长期状态与准备入口，详情 actions 和 badge 按包名限制展示范围。页面显示 Host 部署、Node 来源、候选运行时来源、版本和用途，路径与身份放在可展开详情中。当前 Host 适配器从 boot 信息解析 home/profile，但没有可信 Desktop runtime bridge 时部署标记保持 `unknown`；浏览器端不推断或探测 Desktop 专属路径。

用户先选择来源并生成计划。计划显示资源来源、动作、下载量可用性、写入目录和有效期。点击确认后调用 `start`。同一计划的启动重试保留相同 requestId。页面显示 Host 对 Word、旧式 XLS 和演示文稿逐项验证的 Python 能力。创建和复用环境时，通过全部能力验证后提交绑定。Docio doctor 用 Node PDFium 检查 [PDF 原生文字](resources-and-reading.md#pdf-原生文字)和页图，分别核对合成 PDF 的文字、页数与 PNG 尺寸。未解析到已验证的 Python 绑定时，doctor 仍报告 Node 检查结果，并给出 Python 环境处理提示和非零退出码。

Word 的 Python 能力状态用于实际调用 OLE 内容提取或 Python 静态图片渲染的 DOCX 请求。普通 DOCX 的读取、纯文本导出和通过 Node 解码的图片预览可在页面显示环境尚未准备时运行。需要 Python 的请求在工具错误中附上插件详情的环境准备入口。

作业状态每次间隔至少 1.5 秒轮询，连续失败三次或观察达到两小时后停止并提示刷新。面板卸载只中止观察，不调用取消。显式取消调用 Host 的 `cancel`；提交阶段禁用取消按钮。终态作业会重新读取环境事实。当前实现范围包括 Host 侧 `docioSetup` 管理端点及临时 DSH Web profile 上的 activation/status/plan 路径；Desktop 安装与启用旅程、UI 中 start/reload 操作尚未验证。
