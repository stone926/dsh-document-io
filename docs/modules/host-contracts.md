# 宿主接入与工具合同

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 插件注册与统一配置 | [index.ts](../../src/index.ts)、[config.ts](../../src/config.ts) | [config.test.js](../../test/config.test.js)、[types/host-config.ts](../../test/types/host-config.ts) |
| 作用域挂载、只读注册表与变更保护 | [host/mount.ts](../../src/host/mount.ts)、[tool-registry.ts](../../src/tool-registry.ts)、[fiber-lifecycle.ts](../../src/fiber-lifecycle.ts)、[host/mutation-guard.ts](../../src/host/mutation-guard.ts) | [adapter.test.js](../../test/adapter.test.js) |
| 工具入口、参数与来源授权 | [host/read-tool.ts](../../src/host/read-tool.ts)、[host/image-tool.ts](../../src/host/image-tool.ts)、[host/export-tool.ts](../../src/host/export-tool.ts)、[host/request.ts](../../src/host/request.ts)、[host/source.ts](../../src/host/source.ts)、[host/session-disclosure.ts](../../src/host/session-disclosure.ts) | [host-contract.test.js](../../test/host-contract.test.js)、[session-disclosure.test.js](../../test/session-disclosure.test.js) |
| 展示规划、渲染与合同 | [presentation/](../../src/presentation/window.ts)、[resource-uri.ts](../../src/resource-uri.ts)、[contracts.ts](../../src/contracts.ts)、[contracts/](../../src/contracts/read-v5.schema.json) | [host-errors.test.js](../../test/host-errors.test.js)、[presentation-escape.test.js](../../test/presentation-escape.test.js)、[export-v6-redesign.test.js](../../test/export-v6-redesign.test.js) |

## 工具挂载与作用域协调

- `mountAdapters` 按父到子 agent scope 增量协调 `read`、`read_image`、`export` 的覆盖，并监听 `agent/created`、`agent/disposed`、`tools/change`。
- [tool-registry.ts](../../src/tool-registry.ts) 只读适配宿主 `ToolsService.layers`，保留底层注册对象身份及其 `when` 条件（见 [宿主注册兼容性](../known-limitations.md)）。子 agent 复用相同依赖的祖先绑定；同层已有其他提供者时不覆盖。
- `read` 对普通文本/普通图片直接委托给捕获的原工具定义；`read_image` 与 `read(view="image")` 对文档共用 `renderDocumentImage`。
- `host/mutation-guard.ts` 挂在 `fs/write-intent`、`fs/edit-intent`、`fs/delete-intent` 与 `tools/execute` 上，阻止普通文本工具写入、编辑或删除 `docio://` 路径、文档扩展名文件及已识别二进制文档（返回 `DOCUMENT_TEXT_WRITE_FORBIDDEN`）。

## 工具参数与返回值合同

| 参数（`read`） | 语义 |
| --- | --- |
| `file_path` | provider 路径、支持的 file URI 或绝对 `docio://` URI；遵循三级寻址模型（Level A 根/版本/嵌入/基线 URI 接受 `pages`/`sheet`/`range`/`dpi`/`recalculate`；Level B 单元/对象容器自动归一到默认主叶，可渲染容器在 `view="image"` 下切至 `image.png` 并接受 `dpi`；Level C 可渲染单元主文字叶 `pages/<N>/reading.txt`、`slides/<N>/reading.txt`、`(recalculated/)?sheets/<N>(/ranges/<R>)?/reading.txt`、`layout/pages/<N>/reading.txt` 在 `view="image"` 且无冲突选择器时直接解析到同版本兄弟 `image.png`，其余终端叶拒绝附加选择器并在报错建议中保留已校验的兼容参数与单元定位） |
| `view` | `auto` / `text` / `image` / `outline` |
| `pattern` | 1–200 码点字面搜索词；仅用于文档文本视图，与 `image`/`outline` 互斥 |
| `offset` / `limit` | 1-based 行偏移与返回行数上限（受 `readLimit` 约束）；图片视图拒绝 |
| `pages` | 1-based 页码或区间选择（如 `"3"`、`"1-5"`、`"1,3,5"`、`"all"`）；文本视图仅接受单页，图像视图支持单页、多页及 `"all"`（省略时在图像上限内渲染整篇或全部可见工作表）；与 `sheet`/`range` 互斥 |
| `dpi` | 图像视图按次光栅化分辨率（24–600 整数，省略时使用 `renderDpi`）；文本/搜索/大纲视图与普通文件拒绝 |
| `sheet` / `range` | 精确工作表名与闭合 A1 矩形/单格；`range` 要求 `sheet`，图像视图下省略 `range` 渲染该工作表已用区域 |
| `recalculate` | 仅 XLS/XLSX 文本视图：通过 Office 引擎重算公式并直接返回 `recalculated/` 路由结果 |

- `read` / `read_image` 返回值为 `schemaVersion: 5` 的 `docio-text`、`docio-search`、`docio-outline` 或 `docio-image`（含不带尾斜线的 `root`、`images[]` 数组、可选 `explore` 文档级入口、`documentDisclosure: "compact"`、`sheetReorderedNote` 及可选 `dpi`/`unitTotal`），由 `contracts.ts` 在执行返回前、渲染前和元数据投影时校验结构与字段不变量；`export` 返回值为 `schemaVersion: 6` 的 `docio-export`（按 `delivery: "file" | "directory"` 区分单文件与目录交付，按需附 `assets` 与 `evidence` 摘要）。参数说明集中在 `presentation/guidance.ts`。
- 文本输出默认按 `documentReadBytes`（16 KiB）选取窗口，整体响应受 `readMaxBytes`（50 KiB）约束。`host/session-disclosure.ts` 按细粒度语义事实（文档级头信息、`Explore` 入口、文档级告警、工作簿公式图例、已见版本号、已见行范围与已见图像 `(mount, version, route, dpi)`）追踪会话可见状态：在挂载真实 `Session` 时增量同步 `session.deriveMessages()` 与 `surface.contentGeneration`（自动适配分叉、恢复、压缩替换及策略改写），并通过 `finalizeContent` 钩子在最终模型可见文本与图像块交付后确认记账（PTC 嵌套子调用 `exec.parent !== undefined`、错误结果与被剥离图像块的拦截结果不记账）。当同来源、同版本、同页/对象且渲染 DPI 不低于默认 `renderDpi` 的图片仍在模型可见上下文中时，文本读数中的自动看图告警省略重复的 `view="image"` 催促（多页聚合仅建议尚未查看的页码）且 `(Related: ...)` 跳过已可见图片引用；显式看图请求仍按请求交付。普通紧凑续读（`documentDisclosure: "compact"`）在当前窗口无相对资源引用、局部选区或基线变化时省略重复根头行，并采用精简页尾；相邻续窗的宽表表头（超过 120 字节）若其行号仍在可见上下文中，仅保留简短 `[Sheet ...]` 标识与跨窗合并锚点。搜索（`presentation/search.ts`）与大纲（`presentation/outline.ts`）复用冻结叶行号与字节预算；整篇搜索命中在模型可见文本中按可靠单元分组输出括号单元头（如 `(slide 138)`、`(page 4)`、`(sheet 2 "...")`），查询作用域覆盖告警（`SEARCH_UNREAD_SHEET_MATCH`、`SEARCH_SCANNED_SHEETS`、`SEARCH_WORKBOOK_PROJECTION`）按当前查询独立披露。
- 图片查看先经 `assertImageRoute` 核对当前模型 `inputModalities` 含 `image`（不支持图像输入时返回 `MODEL_DOES_NOT_SUPPORT_IMAGES`），按插件预算（`maxReadImages`、`maxReadImageBytes`、`maxImageBytes`、`maxImagePixels`、`maxImageDimension`）与附件服务 `imageLimits` 逐项取较小值约束，超限整体拒绝，再通过 `attachments.saveImages` 批量提交持久化附件（无裁剪的受支持源图尽量保留原始字节）。
- `read` 与 `read_image` 校验扩展参数 schema 并尊重原工具并发策略（`isConcurrencySafe`），同时提供文档感知的 `presentCall` 卡片视图；`export` 显式声明 `isConcurrencySafe: () => false` 与 `presentCall` 卡片视图。

## 来源授权与版本提示

- `host/source.ts` 通过 `ctx.fs.resolve/stat/readByteRange` 构造有界只读 `Source`，提供 1 字节内容鉴权探针 `authorizeContent`（读取第 1 字节并复核 `stat` 版本与大小），`targetKey`、`resourceNamespace`（world）与会话 `scope`（PDF）共同标识来源；OfficeKit 输出归属 `outputOwner` 在挂载 `subagents` 服务时通过 `subagents.rootOf()` 解析根会话 ID，无服务或 `UNAUTHORIZED` 时回退调用会话 ID。
- 源字节变化后，各会话按自身已见版本独立判断并在首次看到新当前版本时于 `<content>` 首行输出变更提示（首次提示时附 `/versions` 用法一行），由文本、搜索、大纲和图像读取经 `finalizeContent` 确认交付后记录已见版本并消费；`/versions` 列表、显式 `/versions/N` 历史读取、导出、被拦截/改写响应与失败调用不消费。
- 所有文档调用异常统一经 `host/errors.ts` 的 `toHostError` 归一为 `HostDocumentError`（单行且 `<= 600` 码点，详细诊断在 `diagnosticDTO` 中）或宿主原生 `FsError`。

插件设置 `recoveryMode` 可选 `strict`（默认）和 `heuristic`。启发式模式仅补充严谨模式留下的未决字符，选定的推测直接参与正文、搜索与阅读导出。设置页告知用户推测可能出错。普通读取保持连续文本。
