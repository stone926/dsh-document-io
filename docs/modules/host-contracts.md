# 宿主接入与工具合同

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 插件注册与统一配置 | [index.ts](../../src/index.ts)、[config.ts](../../src/config.ts) | [config.test.js](../../test/config.test.js)、[types/host-config.ts](../../test/types/host-config.ts) |
| 作用域挂载、只读注册表与变更保护 | [host/mount.ts](../../src/host/mount.ts)、[tool-registry.ts](../../src/tool-registry.ts)、[host/mutation-guard.ts](../../src/host/mutation-guard.ts) | [adapter.test.js](../../test/adapter.test.js) |
| 工具入口、参数与来源授权 | [host/read-tool.ts](../../src/host/read-tool.ts)、[host/image-tool.ts](../../src/host/image-tool.ts)、[host/export-tool.ts](../../src/host/export-tool.ts)、[host/request.ts](../../src/host/request.ts)、[host/source.ts](../../src/host/source.ts)、[host/session-disclosure.ts](../../src/host/session-disclosure.ts) | [host-contract.test.js](../../test/host-contract.test.js)、[session-disclosure.test.js](../../test/session-disclosure.test.js) |
| 展示规划、渲染与合同 | [presentation/](../../src/presentation/window.ts)、[line-marker.ts](../../src/line-marker.ts)、[structured-cells.ts](../../src/structured-cells.ts)、[resource-uri.ts](../../src/resource-uri.ts)、[contracts.ts](../../src/contracts.ts)、[contracts/](../../src/contracts/read.schema.json) | [host-errors.test.js](../../test/host-errors.test.js)、[presentation-escape.test.js](../../test/presentation-escape.test.js)、[line-marker-contract.test.js](../../test/line-marker-contract.test.js)、[ptc-ergonomics.test.js](../../test/ptc-ergonomics.test.js)、[export-contract.test.js](../../test/export-contract.test.js) |

## 配置页面与运行时更新

- [config.ts](../../src/config.ts) 的普通配置 schema 以 `DocumentSchema` 从包入口导出。[host/live-config.ts](../../src/host/live-config.ts) 逐叶添加 Schemastery 的 `volatile()` 并以 `Config` 导出。DSH Loader 在更新中保留引用，宿主按一批引用的当前值生成配置快照。
- [client/index.ts](../../src/client/index.ts) 在插件管理器的 `plugins.row.config` 插槽注册 `dsh-document-io#document-io`。[action.tsx](../../src/client/settings/action.tsx) 在 `plugins.detail.actions` 中为启用的 DocIO 组合包显示配置按钮。它打开的对话框和独立组件页使用同一编辑器与 `document-io` 配置表单。
- [catalog.ts](../../src/client/settings/catalog.ts) 定义分类、分节和中英文文案。[model.ts](../../src/client/settings/model.ts) 解析 DSH 表单提供的 schema、有效值、继承值、用户覆盖与修订号，按字段路径生成 `set` 和 `unset` 操作。容量与时长先换算成整数再按 schema 校验。
- [page.tsx](../../src/client/settings/page.tsx) 在分类和搜索结果之间共享草稿，保存时调用 `form.mutate(ops, revision)`。只读、校验失败和修订冲突时保留已输入的内容。重置单项或全部设置对应移除用户覆盖。退出页面时释放草稿。对话框滚动区的工具栏与分类导航使用一致的顶部偏移；保存反馈与重置确认位于内容列，不改变分类导航的定位。
- [index.ts](../../src/index.ts) 处理 `loader/volatile-update` 和 `internal/update`。单独更改恢复模式时沿用现有工作区服务。其他有效值改变时建立新的 `WorkspaceServices`，由 [adapter-runtime.ts](../../src/host/adapter-runtime.ts) 将新请求交给新服务，旧服务在最后一个使用它的调用结束后关闭。插件卸载时关闭全部服务。读取行数上限影响 `read` 的工具声明，发生变化时重新注册 `read` 工具。

## 工具挂载与作用域协调

- `mountAdapters` 按父到子 agent scope 增量协调 `read`、`read_image`、`export` 的覆盖，并监听 `agent/created`、`agent/disposed`、`tools/change`。`read` 覆写在同一 scope 注册 `tool:read` 提示段，随绑定一起释放。`tool-registry.ts` 同时探测当前作用域是否为原生根注册表（`NativeToolRegistry`），原生作用域下的 `read` 声明省略 `cells` 参数并精炼参数说明，程序作用域保留完整声明。
- [read-tool.ts](../../src/host/read-tool.ts) 用 [guidance.ts](../../src/presentation/guidance.ts) 的格式说明替换宿主工具描述。`tool:read` 合并文本文件与文档阅读纪律（禁用 `cat`/`sed`/`head`/`tail` 与临时脚本解析），并概括 `read`、`read_image`、`export` 的分工与并发安全特性。`host/request.ts` 对常见的跨生态行号参数（`offset`、`start_line`、`end_line`）提供等价 `lines` 语法提示。
- [tool-registry.ts](../../src/tool-registry.ts) 只读适配宿主 `ToolsService.layers`，通过 `candidate(name, scope)` 查找直接注册和动态引入的定义，按 `admits` 过滤继承工具，保留底层定义身份（见 [宿主注册兼容性](../known-limitations.md)）。子 agent 复用相同依赖与注册表模式的祖先绑定；同层已有其他提供者时不覆盖。
- `read` 与 `read_image` 保留 `host: "bound"` 声明：普通文本连续行读取与普通图片在绑定远程 `execHost` 时直接路由宿主原工具执行；本地调用由 `read` 处理普通文本和文档的文本/大纲读取（使用统一的 `ViewPlan` 与 `deliverWindow`），拒绝图片文件与 `docio://` 图像叶并按作用域权限提示使用 `read_image`。`read_image` 处理普通图片与文档页图、插图及工作表区域渲染（`renderDocumentImage`），支持 `overview=true` 将多页或多选区合成为单张带标签总览图。当当前作用域或模型步骤无可用 `read_image` 时，`read` 与 `export` 的注记、纯图页大纲与错误恢复提示隐藏 `read_image` 建议。
- `host/mutation-guard.ts` 挂在 `fs/write-intent`、`fs/edit-intent`、`fs/delete-intent` 与 `tools/execute` 上，阻止普通文本工具写入、编辑或删除 `docio://` 路径、文档扩展名文件及已识别二进制文档（返回 `DOCUMENT_TEXT_WRITE_FORBIDDEN`）。

## 工具参数与返回值合同

| 参数（`read`） | 语义 |
| --- | --- |
| `file_path` | provider 路径、file URI 或绝对 `docio://` URI。文档、版本、嵌入和基线根接受结构选择。工作表容器或其主叶支持表内选区 |
| `view` | `text`（默认）或 `outline` |
| `content` | `visible`（默认，仅可见正文）、`hidden`（稀疏隐藏/删除项摘录，与 `view="outline"` 互斥）或 `all`（可见与隐藏内容原位合流），与 `docio://` 的 `hidden/`、`all/` 基线对偶 |
| `pages` | PDF 物理页、幻灯片或 Word 布局页。与 `lines` 共用 `N`、`N-M`、`-M`、`N-` 的逗号列表。`1-` 选中全部页。与 `range` 互斥 |
| `range` | XLSX/XLS 表名或 A1 引用字符串，也可为非空数组或 `"*"`（全部非图表工作表，含隐藏与极度隐藏表并在单元标题标明可见性）。支持单格、矩形、整行及整列，与 `pages` 互斥 |
| `lines` | 从 1 开始，各资源独立应用 `N`、`N-M`、`-M`、`N-` 的逗号列表，排序、去重并裁剪前后文 |
| `find` | 字符串、`{text, field?}` 或 `{regex, field?, normalize?}`。字面查询去除首尾空白，正则保留空白，长度均为 1–200 码点。可选工作簿字段为 `value`、`formula`、`comment`、`link`，默认匹配全部可搜字段。Word、演示文稿和 PDF 的 `comment`、`link` 查询定位各自的 `comments.txt`、`links.txt`，搜索和上下文按这些叶的行号交付 |
| `context` | 搜索前后文对称行数，非负整数，范围为 0 至 `readLimit`（默认 2000） |
| `limit` | 整个窗口的输出行数上限，含搜索前后文，最大值为 `readLimit` |
| `recalculate` | XLS/XLSX 文本视图通过 Office 引擎重算公式并返回 `recalculated/` 路由结果 |
| `cells` | 为工作簿和表格资源的交付行附加类型化 `cells[]` 记录（含 `ref`、`row`、`col`、标量 `value` 及可选 `kind`、`formula`、`comment`、`link`），与 `view="outline"` 互斥 |
| `resume` | 分组窗口的续读凭据，绑定来源、查询和位置 |

`read_image` 接受 `pages`、`range`（与 `read` 同语法，支持字符串、数组与 `"*"`，并与 `pages` 互斥）、`dpi`（24–600 整数）与 `overview`（布尔开关，将多页或多区域合成为单张带标签总览图）；可渲染的单元主文字叶在 `read_image` 中解析到同版本兄弟 `image.png`。`export` 接受 `pages`、单个工作表/区域 `range` 字符串（与 `pages` 互斥）和 `dpi`（仅 `png`）。

- `read` 的输入由 [read-arguments.schema.json](../../src/contracts/read-arguments.schema.json) 描述。[read-contracts.ts](../../src/read-contracts.ts) 从同一组字段构建运行时逐 `kind` 校验的精确 schema 与宿主公开的精简单一对象 SDK schema（无顶层 `oneOf`），`read_image` 亦通过 `mergeImageSdkSchema` 公开扁平单一对象 SDK schema。普通文件与文档均提供 `path`、`mode`、`totalLines`、`lines`、`notes` 和 `window`；所有文档结果（含 `docio-view`、`docio-image` 与 `docio-export`）均提供顶层 `root`，结构化 `notes` 附带由策略单源派生的可读 `message`。每行包含局部 `number`、`text`、`role`（`body`、`hit`、`context`、`outline`）、文档单元归属 `unit`、生成标记行上的可选 `marker`（`page`、`visual-only-page`、`slide`、`sheet`、`layout-intro`，由 [line-marker.ts](../../src/line-marker.ts) 定义并在构建、校验与展示之间共用）及 `cells=true` 时的类型化单元格数组 `cells`，搜索的 `find` 保存规范查询。`window.stop` 记录结束原因，`window.next` 是完整续读参数或 `null`。
- 多叶、普通文件、有限行区间、正则、字段和上下文查询使用 `docio-view`。[result.ts](../../src/view/result.ts) 将每组的原始行和结构化注记放在顶层 `lines`、`notes`，用从 0 开始的 `group` 指向 `groups` 里的来源。每组记录独立 `file_path`、`totalLines`、位置 `part`、结构化表头与合并上下文 `context`、呈现提示 `hints` 和适用的质量、导航、关联资源与省略计数。顶层 `totalLines` 为当前窗口所列各叶的源行数之和。空组保留其位置；跨组提示位于顶层 `hints`。
- `read` / `read_image` 的紧凑单叶和图片结果包含 `docio-text`、`docio-search`、`docio-outline` 或 `docio-image`（含不带尾斜线的 `root`、`images[]` 数组、可选 `explore` 文档级入口、`documentDisclosure: "compact"`、`sheetReorderedNote` 及可选 `dpi`/`unitTotal`），由 `contracts.ts` 在执行返回前、渲染前和元数据投影时校验结构与字段不变量；`export` 返回值为 `docio-export`（按 `delivery: "file" | "directory"` 区分单文件与目录交付，按需附 `assets` 与 `evidence` 摘要）。[export-contracts.ts](../../src/export-contracts.ts) 复用阅读模板的 `source` 和 `notes`。SDK 使用单个对象，发布器在创建目标前校验交付类型对应的必填字段与互斥载荷。参数说明集中在 `presentation/guidance.ts`。
- [read-card.ts](../../src/presentation/read-card.ts) 在元数据投影时从平铺行恢复各组，构造 DSH 阅读卡片的 `offset`、`lines`（剥离内部 `marker` 字段）和 `totalLines`。组内行号加上前面各组的总行数，保留稀疏选区的间隔。多组首行按 `marker` 与单元类型决定是否补充页、幻灯片或工作表选区标记。`meta.docio.groups` 和交付模型的文本保留每组的局部行号。普通文件保留语言提示。
- [client/index.ts](../../src/client/index.ts) 在 `tool.call.images` 声明存续期间注册 `tool.call.toolview` 的 `read` 项。原生文本行使用卡片元数据，回放仅有分组数据的记录时按同一规则还原窗口。成功且含图片块的记录在展示副本中使用 `read_image` 调用名，由原生图片行校验附件，通过 `conversation.images.content` 和会话提供的加载器展示。会话记录保持原调用名。
- `documentDisclosure` 的 `compact` 标识已披露的整篇信息。转换来源由 `facts.converted` 提供，值来源与公式语法分开投影。默认通读的 `docio-text` 可附带 `repetitions`，结构化行与卡片数据保留展开内容。
- [read-disclosure.ts](../../src/host/read-disclosure.ts) 在最终预算确定后记录窗口预期正文和附属说明。交付确认按规范地址核对实际消息的编号行与未编号提示，查找、目录及复述上下文独立处理。[disclosed.ts](../../src/presentation/disclosed.ts) 展开合并提示及共享单元的编号。会话最多保留 512 个提示键，按版本和范围重用。
- 文本输出响应受 `readMaxBytes`（默认 50 KiB，与 DSH 原生一致）约束；`documentReadBytes`（默认 `0` 跟随 `readMaxBytes`）仅对文档默认读取生效，普通文本始终使用 `readMaxBytes`；当 `documentReadBytes` 显式低于 `readMaxBytes` 时，`planWindow` 与 `planViewWindow` 在剩余未读内容不超过目标预算 40% 且整窗可装入 `readMaxBytes` 时自动吸附至末尾。`output.render`、`output.presentationMeta` 与 `disclosureRecord` 通过 [presentation/disclosure.ts](../../src/presentation/disclosure.ts) 的 `cachedContentBlocks` 共享单次渲染结果。`host/session-disclosure.ts` 按细粒度语义事实（文档级头信息、`Explore` 入口、文档级告警、工作簿公式图例、已见版本号、已见行范围与已见图像 `(mount, version, route, dpi)`）追踪会话可见状态：每次成功响应（含 `docio-text` 与文档根 `docio-view`）生成披露记录随 `meta.docio.disclosure` 持久化；在挂载真实 `Session` 时按 `session.deriveMessages()` 与 `session.snapshotEvents(fromSeq)` 增量索引 `tool/result` 记录（复杂度 $O(E)$），交付时经 `finalizeContent` 以内容摘要核对后记账；同一并发批次内的并行调用通过会话级飞行态预占（`exec.token`）协同文档头、图例、版本变更横幅及并发 `read_image` 页面状态，避免同批次重复输出。当同来源、同版本、同页/对象且有效渲染 DPI 不低于默认 `renderDpi` 的图片仍在模型可见上下文或同批次渲染中时，阅读和导出结果中的自动看图告警省略重复的 `read_image` 催促；超过 4 页的批量看图提示优先推荐 `read_image(pages="...", overview=true)`。普通紧凑续读（`documentDisclosure: "compact"`）在 `docio-text` 与单叶文档根 `docio-view` 上均在满足无相对资源引用条件时省略重复根头行。搜索（`presentation/search.ts`）的行长上限统一遵循配置的 `readMaxLineLength`（默认 2000）且仅在摘录短于原文时裁剪；大纲（`presentation/outline.ts`）复用冻结叶行号与字节预算。
- 图片查看先经 `assertImageRoute` 核对当前模型 `inputModalities` 含 `image`（不支持图像输入时返回 `MODEL_DOES_NOT_SUPPORT_IMAGES`），单消息独立图片数量与总字节遵循宿主附件服务 `imageLimits`，单张图片同时受 `maxImageBytes` 与 `maxImagePixels` 约束，超限整体拒绝，再通过 `attachments.saveImages` 批量提交持久化附件（无裁剪的受支持源图尽量保留原始字节）。
- 图片交付按未编号标签与相邻的非空图像附件核对，记录可见实例、源版本及由归一化尺寸折算的有效 DPI；[presentation/image.ts](../../src/presentation/image.ts) 与 [presentation/disclosure.ts](../../src/presentation/disclosure.ts) 共用 `effectiveImageMetrics`，附件发生缩小（`originalDimensions`）时在模型可见头中如实标注有效 DPI 与原始像素尺寸。概览与单页分开处理。原生 `read_image` 多图输入在尺寸相同且无缩放时于标题显示一次共用尺寸与 DPI，否则逐图标注。启用 `overview=true`（或程序调用多图默认）时，面板上限遵循配置 `maxOverviewPanels`（默认 `0` 跟随 `maxDocumentPages` 并受附件单图尺寸/像素限制），多于 4 页且未显式指定 `dpi` 时自动按面板数缩放栅格化分辨率，由 `imageOverview` 生成一张有序总览图，`panels` 记录各原图 URI 与标签。隐藏幻灯片按编号合并，工作表隐藏信息随表名显示。
- 工具与配置说明、窗口提示、图片注记、导出提示与宿主错误文案省略末尾句号，多个句子之间保留分隔。PDF 诊断消息也省略末尾句号。诊断文本的展示处理限于生成的说明，正文行、路径、参数值和结构化证据按各自的数据规则交付。
- `read` 与 `read_image` 校验扩展参数 schema 并尊重原工具并发策略（`isConcurrencySafe`），同时提供文档感知的 `presentCall` 卡片视图；`export` 显式声明 `isConcurrencySafe: () => false` 与 `presentCall` 卡片视图。

- `host/session-disclosure.ts` 以挂载、版本、来源与可见性记录已交付的单项提示。窗口按构造时可见的正文行区间决定是否复述表头。相邻续读保留整表定位和跨入合并值，跳读恢复表头。已读正文区间只来自披露记录中的行区间，`N- ` 上下文行不计入。整页、独立图片和表格局部使用各自的资源标识。注记参数 `overlay` 标出表格裁剪的重叠图层，`estimated` 标出按尺寸估算的工作表区域。标记与当前附件相符的独立图片在后续正文中可以缩成图号。

## 来源授权与版本提示

- 普通文本、文档读取、图像渲染与导出共用 [host/source.ts](../../src/host/source.ts) 的 `resolveWorkingDirectory` / `requireWorkingDirectory`，优先通过 `ctx.workingDirectory.ensure` 解析会话当前活跃目录（未挂载服务时回退 `workingDirectory.get` 与 `session.header.cwd`）。经 `ctx.fs.resolve` 解析目标后，文件缺失时发出 `fs/observed` 的 `absent` 事件；读取成功后发出 `present` 事件，供宿主编辑与写入策略使用。
- 普通文本文件在单文件无过滤连续分页时使用简洁工作区相对路径与 `lines="<next>-"` 续读参数；多部分与过滤视图使用 `resume` 续读游标。

- `host/source.ts` 通过 `ctx.fs.resolve/stat/readByteRange` 构造有界只读 `Source`，提供 1 字节内容鉴权探针 `authorizeContent`（读取第 1 字节并复核 `stat` 版本与大小），`targetKey`、执行世界标识（优先取宿主 `ctx.fs` 命名空间，默认 `dsh-local`）与会话 `scope`（PDF）共同标识来源；OfficeKit 输出归属 `outputOwner` 在挂载 `subagents` 服务时通过 `subagents.rootOf()` 解析根会话 ID，无服务或 `UNAUTHORIZED` 时回退调用会话 ID。
- 源字节变化后，各会话按自身已见版本独立判断并在首次看到新当前版本时于响应首行输出变更提示（首次提示时附 `/versions` 用法一行），由原生文本、搜索、大纲和图像读取经 `finalizeContent` 确认交付后记录已见版本并消费；PTC 子调用只读感知会话身份与变更状态而不消费注册表通知；`/versions` 列表、显式 `/versions/N` 历史读取、导出、被拦截/改写响应与失败调用亦不消费。
- 所有文档调用异常统一经 `host/errors.ts` 的 `toHostError` 归一为 `HostDocumentError`（单行且 `<= 600` 码点，详细诊断在 `diagnosticDTO` 中）或宿主原生 `FsError`。

插件设置 `recoveryMode` 可选 `strict`（默认）和 `heuristic`。启发式模式还处理未决字符、PDF 双栏顺序和行内图形、演示稿几何连线与跨框检索，以及电子书大纲摘录。导航从冻结资源取得对应版本的模式。
