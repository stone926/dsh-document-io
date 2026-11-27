# 初始化与 CLI

[setup-manager.ts](../../src/setup-manager.ts) 由 Host 初始化服务与 [cli-command.ts](../../src/cli-command.ts) 共用。CLI 入口为 [cli.ts](../../src/cli.ts)，提供 `docio status`、`docio setup`、`docio doctor`。生产包的 `bin.docio` 指向 `dist/cli.js`。

`--home` 表示 DSH home 根目录；省略时使用 `DSH_HOME`，再回退到 `~/.dsh`。`--profile` 为 DSH home 的 `profiles` 下的 profile 目录名；CLI 与 GUI 使用相同名称作为绑定作用域。`setup` 必须显式指定该名称，路径分隔符、`.`、`..` 和两端空格在 CLI 解析阶段被拒绝。只读状态可在未选择 profile 时返回选择提示。

## 选择、计划和执行

`status` 调用 `inspect()`，展示本地运行时候选、绑定和能力状态。`setup` 接受 `--python PATH` 或 `--download-python`，并接受 `--uv PATH` 或 `--download-uv`。同一种资源的路径和下载选择互斥；未完成选择时只展示候选和选择提示。

选择完成后，`setup` 调用 `plan(selection)` 输出计划；默认到此返回。`--yes` 使 CLI 调用 `start({requestId, planId})`，轮询该作业直到终态，并依据成功、失败或取消设置退出码。`--download-python`、`--download-uv` 分别表示用户选择私有解释器或工具下载；实际取得发生在已确认的作业中。

`--proxy URL` 与 `--offline` 通过 manager 的 network 配置传递。CLI 默认隐藏路径和完整诊断，高级输出由 `--advanced` 打开；URL 中的用户信息、查询串与 fragment 始终清除。进度输出使用阶段与核心提供的实际字节数据。

Ctrl+C 将当前作业显式交给 `cancel(jobId)`，等待取消完成及作业终态后关闭 manager。CLI 关闭时调用 `close()`。计划展示、只读状态和 help/version 不调用 start。

## doctor

[doctor.ts](../../src/doctor.ts) 导出 `runDoctor`。CLI 通过 `resolveBinding()` 取得可用的已验证 profile 环境并将绑定传给诊断。绑定无法解析时仍执行 Node 检查，输出 `pythonEnvironment` 设置状态，将依赖 Python 的能力标为不可用并返回非零退出码。help/version 在创建 manager 之前返回。

诊断检查 Node PDFium 文本和页图、XLSX 工作簿与 PPTX 结构读取。合成工作簿校验公式与保存值，合成演示稿校验幻灯片文字和页数，合成 PDF 校验文字与 PNG 尺寸。CLI 在解析到已验证的 Python 绑定后请求原始 DOC 的健康状态，结果列在 `legacyDoc`。Office 转换、重算和渲染依赖目标 DSH Host 的 Office 服务，CLI 报告 `requires-target-host`。

独立 CLI 的 Node 是执行该命令的进程；其检查不能证明另一个 DSH Host 的共享 provider 已挂载，也不能证明真实文档的视觉保真。合成诊断只使用临时生成的文件。

## 私有环境、绑定与生命周期

`SetupManager` 将数据保存在 `<DSH home>/document-io`。其中 `tools/`、`python/`、`cache/`、`tmp/` 保存 docio 管理的工具、可选私有基础 Python、缓存和临时文件；`environments/<generation>/` 保存版本化项目副本、隔离 venv、`owner.json` 与验证后的 `manifest.json`。`setup-state/` 保存计划、作业、请求幂等记录、最新作业索引、健康记录、取消请求和共享环境声明；`bindings/<profile-hash>.json` 将 Host profile 名绑定到一个已验证代次。

环境身份由 base 解释器身份、`pyproject.toml`、`uv.lock`、setup policy 和 worker protocol 共同确定。相同身份且验证仍有效的私有代次可以复用；新建代次完成安装和验证后才写入 profile binding。失败的候选代次不能替换已有 binding。绑定解析还会复核 owner 状态、项目锁哈希、隔离配置、venv 可执行文件指纹、base 解释器身份及当前代码要求。

原始 DOC 的盘点、转换副本中的字段标记与二进制正文读取在发出 `word_legacy`、`word_prepare_doc` 或 `word_binary` 请求时解析当前 profile binding，并核对 `word` 能力。每次请求使用已绑定代次的绝对解释器路径，排队和绑定检查共用该请求的时限。缺少可用绑定或能力时，请求返回 `DOCUMENT_SETUP_REQUIRED`。下一次请求发现解绑、能力失效或代次切换时，原 worker 停止接收新请求，已接收的任务结束后关闭。

并发锁以 `<DSH home>/document-io/locks/` 下的进程声明文件实现，profile 作业、管理运行时和环境身份分别加锁。Windows 上打开其他参与者的声明遇到 `EPERM` 时，申请者在加锁时限内短暂重试同一文件。读到的票号参与排序，路径消失后才跳过该声明。持续的打开错误、等待超时和取消会结束本次申请。

共享环境用 claims 记录活跃使用者。作业记录按阶段持久化；Host 进程退出后仍处于非终态的作业报告为 interrupted。显式 `cancel(jobId)` 请求取消并等待终态；提交 binding 的 committing 阶段不可取消。取消共享准备时，仅在没有其他活跃 claim 时中止底层计算。关闭服务会停止 Host 持有的作业；GUI 面板关闭只停止状态观察。

当前 setup policy 将初始化验证范围限定为 Windows x64 Host 与采用标准 GIL ABI 的 CPython 3.12–3.14；`worker/pyproject.toml` 声明同一 Python 兼容范围，`uv.lock` 锁定已验证的依赖解析，保证安装可复现。managed Python 默认仍为 SHA-256 校验的 Astral python-build-standalone CPython 3.12.13；managed uv 默认仍为 SHA-256 校验的 0.11.13。外部 uv 需至少为 0.11.13，且现场探测确认包含锁定安装及私有 Python 下载所需的全部 CLI flags。其他 Host 平台没有列入当前验证支持矩阵。Host Node 需满足 policy 中的最低版本。来源不明的解释器需要显式选择，conda 和 pyenv base 当前会被拒绝；外部 base 不会被修改，安装的 Python 依赖落在 docio 私有 venv 中。

Desktop 专属运行时仅在可信 Host bridge 提供载荷事实时参与发现。当前 Host 接入未提供该 bridge，因此 deployment 保持 `unknown`，不会仅凭 profile 名推断为 Desktop，也不会宣称已发现 Desktop 捆绑 Python 或 uv。PATH 候选需要在具体选择后重新探测。

初始化验证核对原始 DOC 所用的锁定依赖，生成一份二进制 DOC，并通过私有 worker 验证正文文字与原件 SHA-256 绑定。能力状态的 `word` 字段记录这项检查。

## 脚本入口

[scripts/setup.py](../../scripts/setup.py) 输出已安装 `docio setup` 的迁移说明并以退出码 2 返回；该文件保留为明确的入口提示。[scripts/doctor.mjs](../../scripts/doctor.mjs) 为命令参数加上 `doctor` 后调用共同 CLI。
