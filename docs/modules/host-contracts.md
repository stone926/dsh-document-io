# 宿主接入与工具合同

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 插件注册与统一配置 | [index.ts](../../src/index.ts)、[config.ts](../../src/config.ts) | [config.test.js](../../test/config.test.js)、[types/host-config.ts](../../test/types/host-config.ts) |
| 作用域挂载、只读注册表与变更保护 | [host/mount.ts](../../src/host/mount.ts)、[tool-registry.ts](../../src/tool-registry.ts)、[host/mutation-guard.ts](../../src/host/mutation-guard.ts) | [adapter.test.js](../../test/adapter.test.js) |
| 统一查询语法、来源展开与续读游标 | [query/compile.ts](../../src/query/compile.ts)、[query/parser.ts](../../src/query/parser.ts)、[query/format.ts](../../src/query/format.ts)、[query/sources.ts](../../src/query/sources.ts)、[query/tasks.ts](../../src/query/tasks.ts)、[query/plan.ts](../../src/query/plan.ts)、[query/cursor.ts](../../src/query/cursor.ts)、[host/query-args.ts](../../src/host/query-args.ts) | [query-syntax.test.js](../../test/query-syntax.test.js)、[query-compile.test.js](../../test/query-compile.test.js)、[query-sources.test.js](../../test/query-sources.test.js)、[search-flags.test.js](../../test/search-flags.test.js) |
| 工具入口、参数与来源授权 | [host/read-tool.ts](../../src/host/read-tool.ts)、[host/query-read.ts](../../src/host/query-read.ts)、[host/read-execute.ts](../../src/host/read-execute.ts)、[host/image-tool.ts](../../src/host/image-tool.ts)、[host/query-image.ts](../../src/host/query-image.ts)、[host/export-tool.ts](../../src/host/export-tool.ts)、[host/query-export.ts](../../src/host/query-export.ts)、[export/outline.ts](../../src/export/outline.ts)、[host/source.ts](../../src/host/source.ts)、[host/session-disclosure.ts](../../src/host/session-disclosure.ts) | [query-read.test.js](../../test/query-read.test.js)、[host-contract.test.js](../../test/host-contract.test.js)、[read-image-query.test.js](../../test/read-image-query.test.js)、[export-query.test.js](../../test/export-query.test.js)、[session-disclosure.test.js](../../test/session-disclosure.test.js) |
| 展示规划、渲染与合同 | [presentation/view-window.ts](../../src/presentation/view-window.ts)、[presentation/view.ts](../../src/presentation/view.ts)、[presentation/guidance.ts](../../src/presentation/guidance.ts)、[resource-uri.ts](../../src/resource-uri.ts)、[contracts.ts](../../src/contracts.ts)、[contracts/](../../src/contracts/read.schema.json) | [host-errors.test.js](../../test/host-errors.test.js)、[presentation-escape.test.js](../../test/presentation-escape.test.js)、[export-contract.test.js](../../test/export-contract.test.js)、[presentation-navigation.test.js](../../test/presentation-navigation.test.js) |

## 配置页面与运行时更新

- [config.ts](../../src/config.ts) 的普通配置 schema 以 `DocumentSchema` 从包入口导出。[host/live-config.ts](../../src/host/live-config.ts) 逐叶添加 Schemastery 的 `volatile()` 并以 `Config` 导出。DSH Loader 在更新中保留引用，宿主按一批引用的当前值生成配置快照。
- [client/index.ts](../../src/client/index.ts) 在插件管理器的 `plugins.row.config` 插槽注册 `dsh-document-io#document-io`。[action.tsx](../../src/client/settings/action.tsx) 在 `plugins.detail.actions` 中为启用的 DocIO 组合包显示配置按钮。它打开的对话框和独立组件页使用同一编辑器与 `document-io` 配置表单。
- [catalog.ts](../../src/client/settings/catalog.ts) 定义分类、分节和中英文文案。[model.ts](../../src/client/settings/model.ts) 解析 DSH 表单提供的 schema、有效值、继承值、用户覆盖与修订号，按字段路径生成 `set` 和 `unset` 操作。容量与时长先换算成整数再按 schema 校验。
- [page.tsx](../../src/client/settings/page.tsx) 在分类和搜索结果之间共享草稿，保存时调用 `form.mutate(ops, revision)`。只读、校验失败和修订冲突时保留已输入的内容。重置单项或全部设置对应移除用户覆盖。退出页面时释放草稿。
- [index.ts](../../src/index.ts) 处理 `loader/volatile-update` 和 `internal/update`。单独更改恢复模式时沿用现有工作区服务。其他有效值改变时建立新的 `WorkspaceServices`，由 [adapter-runtime.ts](../../src/host/adapter-runtime.ts) 将新请求交给新服务，旧服务在最后一个使用它的调用结束后关闭。插件卸载时关闭全部服务。读取行数上限影响 `read` 的工具声明，发生变化时重新注册 `read` 工具。

## 工具挂载与作用域协调

- `mountAdapters` 按父到子 agent scope 增量协调 `read`、`read_image`、`export` 的覆盖，并监听 `agent/created`、`agent/disposed`、`tools/change`。`read` 覆写在同一 scope 注册 `tool:read` 提示段，随绑定一起释放。
- [read-tool.ts](../../src/host/read-tool.ts) 用 [guidance.ts](../../src/presentation/guidance.ts) 的完整格式说明替换宿主工具描述。`tool:read` 概括 `read`、`read_image` 与 `export` 的分工与长文档定位流程；共享查询引导、各工具参数描述和示例集中在 `guidance.ts`。
- [tool-registry.ts](../../src/tool-registry.ts) 只读适配宿主 `ToolsService.layers`，通过 `candidate(name, scope)` 查找直接注册和动态引入的定义，按 `admits` 过滤继承工具，保留底层定义身份（见 [宿主注册兼容性](../known-limitations.md)）。子 agent 复用相同依赖的祖先绑定；同层已有其他提供者时不覆盖。
- 三个工具都先经 `src/query/` 编译 `query`、展开来源并冻结有序任务，再按工具能力和交付方式执行。`read` 处理普通文本和文档的文本/大纲读取；`read_image` 处理普通图片（转交宿主原生图片工具）与文档页图、插图及工作表区域渲染（`WorkspaceServices.renderResources`）；`export` 处理文档转换、提取、渲染与原始字节导出。当当前作用域或模型步骤无可用 `read_image` 时，`read` 与 `export` 的注记、纯图页大纲与错误恢复提示隐藏 `read_image` 建议。文档工具使用本机文件系统。
- `host/mutation-guard.ts` 挂在 `fs/write-intent`、`fs/edit-intent`、`fs/delete-intent` 与 `tools/execute` 上，阻止普通文本工具写入、编辑或删除 `docio://` 路径、文档扩展名文件及已识别二进制文档（返回 `DOCUMENT_TEXT_WRITE_FORBIDDEN`）。

## 工具参数与返回值合同

### 参数

| 工具 | 参数 | 语义 |
| --- | --- | --- |
| `read` | `query` | 非空查询字符串。首读提供；与 `resume` 二选一 |
| `read` | `resume` | 前一窗口 `window.next` 中的完整不透明游标；与 `query` 二选一 |
| `read` | `limit` | 整个窗口的输出行数上限，含搜索前后文，为 1 至 `readLimit` 的整数。省略时以字节目标为主 |
| `read_image` | `query` | 非空查询字符串。整次调用交付一个有序图像批次 |
| `read_image` | `dpi` | 24–600 的整数，默认使用 `renderDpi` |
| `export` | `query` | 非空查询字符串，选择来源、内容层、选区与呈现方式 |
| `export` | `format` | 导出格式：`pdf`、`docx`、`odt`、`xlsx`、`ods`、`pptx`、`odp`、`text`、`markdown`、`html`、`json`、`csv`、`tsv`、`png`、`original`、`xml` |
| `export` | `output` | 输出文件或目录路径；省略时托管在工作区 `.agents/docio/export/` 下 |
| `export` | `dpi` | 24–600 的整数，只适用于 `png` |
| `export` | `assets` | 仅 `text`、`markdown`、`html`、`json`；单任务可传布尔值或目录路径，批次只接受布尔值 |
| `export` | `evidence` | 证据与清单；单任务可传布尔值或目录路径，批次只接受布尔值 |

- `query` 与 `resume` 在 `read` 中恰好提供一个。`limit` 超过 `readLimit`、`dpi` 超出 24–600、`query` 为空、`resume` 为空或同时给出两者，都在读取来源前以 `INVALID_ARGS` 拒绝。
- 未声明字段一律拒绝。`file_path`、`view`、`content`、`pages`、`lines`、`range`、`recalculate`、`find`、`context` 等字段名的错误消息会提示将路径与阶段写入 `query`。`read` 的公开参数为 `query`、`resume`、`limit`；`read_image` 为 `query`、`dpi`；`export` 为 `query`、`format`、`output`、`dpi`、`assets`、`evidence`。
- 参数表由 [read-arguments.schema.json](../../src/contracts/read-arguments.schema.json)、[export-arguments.schema.json](../../src/contracts/export-arguments.schema.json) 与 [image-tool.ts](../../src/host/image-tool.ts) 的 `IMAGE_PARAMETERS` 声明；参数说明文本与工具描述位于 [guidance.ts](../../src/presentation/guidance.ts)。

### 查询语法与阶段

```text
query       = rootPipe { ";" rootPipe }
rootPipe    = origin { "|" step }
origin      = paths | "(" query ")"
paths       = path { SP path }
step        = stage | "(" arm ";" arm { ";" arm } ")"
arm         = step { "|" step }

stage       = "recalc" | "visible" | "hidden" | "all" | "outline"
            | "pages" SP spans | "range" SP area { SP area }
            | "lines" SP spans | search
spans       = span { "," span }
span        = n | n "-" n | "-" n | n "-"
area        = "*" | sheet | address | sheet "!" address
search      = "rg" { SP flag } [ SP "--" ] SP pattern
flag        = "-F" | "-i" | "-Fi" | "-iF" | "--raw"
            | ("-A" | "-B" | "-C") SP count
            | "--field" SP ("value" | "formula" | "comment" | "link")
```

- **词法与引号**：空白和换行分隔词，`|`、`;`、`(`、`)` 是操作符。单引号或双引号可包住空白、操作符和特殊字符；内部同种引号写两次，反斜线保持原值。相邻的带引号与不带引号片段构成同一个路径（如 `'Annual Reports'/*.pdf`）。引号中的任意字符（包括 `*`、`?`、`[`、`]`、`{}`、`,`、`!`、`;`、`|` 与括号）都按字面处理，只有未引用字符进入模式层。路径词首个未引用 `!` 是排除标记，其余位置的 `!` 是字面字符。`--` 结束 `rg` 选项，用于以 `-` 开头的模式（或给模式加引号）。
- **路径与来源**：一个 origin 可写多个路径词，按书写顺序各自展开为有序来源；支持精确路径、`file://` URI、精确 `docio://` 资源 URI、`*`（当前路径段内零个或多个字符）、`?`（一个 Unicode 码点）、整段 `**`（零级或多级目录）、段内连续 `*`（等价于普通 `*`）、字符类 `[...]`/`[!...]`/`[^...]`（成员、按 Unicode 码点的范围及 `]`/`-`/`[` 的边界规则，匹配一个码点）、递归/嵌套花括号枚举（顶层逗号、允许空备选、多处花括号按从左到右的笛卡尔积）以及数字与同大小写 ASCII 字母序列 `{1..5}`/`{01..03}`/`{5..1..2}`/`{a..e}`（端点前导零触发补零，负号不计宽度，步长为正整数，方向由端点决定）。只有完整合法的构造才成为元语法：未闭合 `[` 从该 `[` 到所在路径段末尾按字面（其中的 `*`、`?`、`{` 不再触发模式），有闭合但非法的字符类整段字面，无顶层逗号且非合法序列的平衡 `{...}` 整段字面且其中的 `*`、`?`、`[`、`{` 不再触发别的模式，错配或未闭合花括号按字面；合法花括号嵌套上限 16 层。路径词首个未引用 `!` 是排除词，去掉 `!` 后按同一模式语法解析；同一来源列表（分支臂首个阶段之前的全部路径词）的排除词共同过滤该列表全部正项的规范化绝对显示路径，相对模式按 cwd 词法规范化，支持绝对路径与 `**`；排除不遍历文件系统、不要求路径存在、不占 1024 来源预算，但遍历成本仍计入。每列表最多 64 个排除词、每词最多 4096 个码点；只有排除词或去掉 `!` 后为空在文件访问前报错误；`docio://` 来源不受影响。目录不隐式递归；通配符默认跳过以点开头的路径段，显式点前缀可选中；递归不跟随目录符号链接或联接点，并按目标身份检测环。模式段和字面段的名称比较遵循宿主文件系统的大小写语义：宿主可判定为忽略大小写时按大小写折叠匹配，否则精确匹配。展开顺序为路径词序 → 花括号枚举顺序 → 单个模式内规范相对路径的码点序；同一来源表达式内按宿主目标键或规范 `docio://` 地址去重并保留首次出现；全部正项被排除时按无匹配处理。整词全部引用且包含 `* ? [ {` 的字面路径不存在时，在 `Source not found` 上追加引号用法提示。
- **分组与顺序**：顶层 `A; B` 按书写顺序汇集两棵查询树；`(A; B) | S` 把 S 分别应用于 A、B 的结果。`X | (S; T)` 对 X 的每个输入先执行 S 再执行 T，输入间顺序为 `X1/S, X1/T, X2/S, X2/T`。右侧分组之前若有一个有限的 `pages` 选区或包含多个显式区域的 `range`，该选区先拆成逐页或逐区域的输入，再按上述顺序展开（`a.pdf | pages 1-2 | (rg x; rg y)` 得到页 1/x、1/y、2/x、2/y）；开放页界与 `range *` 保持单个输入直到绑定来源。左侧分组保持臂优先顺序。显式写出的不同分支分别保留；同一来源列表内，相同阶段序列解析到同一来源目标的重复绑定只保留首次出现。
- **阶段顺序**：沿每条从来源到终点的路径，阶段依次为 `recalc` → `visible`/`hidden`/`all` → `outline` → `pages`/`range` → `lines` → `rg`。每栏至多一次，`pages` 与 `range` 互斥，`rg` 为终点；任何阶段都可作为分支入口。合流后的公共后缀按分支分别校验，例如 `(a.pdf | pages 1; b.pdf) | pages 2` 因首个分支重复选页而拒绝整条查询，`(a.pdf | pages 1; b.pdf | pages 2) | rg risk` 合法。
- **`read` 的阶段**：`recalc`、`visible`/`hidden`/`all`、`outline`、`pages`、`range`、`lines` 与 `rg` 均可用。`pages` 指 PDF 物理页、源幻灯片或 Word 布局页；`range` 指数值、名称或以空白分隔的多个工作表/区域；`lines` 在每个资源内按 1 起始的闭区间解释；`rg` 在选区内匹配。
- **`read_image` 的阶段**：只接受来源选择与 `pages`、`range`。内容层、`recalc`、`outline`、`lines`、`rg` 在编译期以“`read_image` does not support …”拒绝。
- **`export` 的阶段**：`recalc`、`visible`/`hidden`/`all`、`outline`、`pages`、`range` 可用；`lines` 与 `rg` 被拒绝。`hidden`/`all` 只适用于 `text`、`markdown`、`html`、`json`、`csv`、`tsv`；`outline` 只适用于 `text`、`markdown`、`html`、`json`；`recalc` 只适用于工作簿及 `xlsx`/`ods`/`pdf`、提取族格式；`pages` 不可用于 `csv`/`tsv`、`original`/`xml` 或除 `pdf` 外的 Office 转换格式；`range` 不可用于 `original`/`xml` 或 Office 转换格式。源格式相关约束在绑定来源后判定。
- **`rg` 选项**：默认是区分大小写的 RE2 正则（RE2JS 左端最长匹配），启用 NFKC 与排版连接增强。`-F` 是字面查找；`-i` 忽略大小写；`-Fi`（`-iF` 规范化为 `-Fi`）同时设置两者；`--raw` 关闭增强与布局连接。`-A N`/`-B N` 取命中后/前的行，`-C N` 取两侧；`N` 为 0 至 `readLimit` 的整数，`-C` 与单侧标志互斥。`--field value|formula|comment|link` 限定匹配字段。模式长度为 1 至 200 个 Unicode 码点，引号内空白保留。未知选项、重复设置、缺少参数、多余操作数与无效正则在打开文档前拒绝；`outline` 与 `--field` 互斥。
- **静态限制**：阶段展开最多 4096 个分支，合法花括号展开最多 4096 个备选、嵌套最多 16 层；一次查询最多展开 1024 个来源、遍历 20000 个目录项；每来源列表最多 64 个排除词、每词最多 4096 个码点。合法花括号构造超限在访问文件系统前报错，不产生部分结果。`pages` 的闭合区间在编译期按 `maxDocumentPages` 校验；`range` 在工作表引用解析器中规范化（绝对标记去除、重复区域合并、`'Q 1'!A1:F20` 等规范拼写）。规范查询由 [format.ts](../../src/query/format.ts) 生成：` | `、`; `、`(arm; arm)`、规范区间、规范区域、`-Fi`、`-C N` 或 `-A/-B`、`--field` 和最小引号。
- **`pages` 截断**：闭合页区间在绑定每个来源后按该来源可用页数截断超出末页的部分（`pages 1-3` 对两页文档选中 1–2）；起点超过可用页数的区间仍报 `DOCUMENT_PAGE_OUT_OF_RANGE`。`read`、`read_image` 与 `export` 使用同一规则；开放页界 `N-` 按实际末页解析。
- **错误位置**：解析、阶段、工具能力、静态参数和正则错误在文件访问前抛出，带 UTF-16 字符范围与附近片段，归一为 `HostDocumentError('INVALID_ARGS')`，消息形如 `Invalid query at chars 12-20 near "…": …`。来源展开错误带路径词范围；字面路径不存在映射为 `DOCUMENT_SOURCE_NOT_FOUND`，其余为 `INVALID_ARGS`；整词引用且含 `* ? [ {` 的字面路径不存在时，该错误消息追加引号用法提示（存在同名文件时不提示）。

### `read` 返回值：`docio-view`

公开 `read` 始终返回 `docio-view`；单来源单叶也按序列窗口交付为单组视图。值在执行返回前、渲染前和元数据投影时由 [contracts.ts](../../src/contracts.ts) 与 [view/contract.ts](../../src/view/contract.ts) 校验。

| 顶层字段 | 语义 |
| --- | --- |
| `kind` | `docio-view` |
| `path` | 路径摘要：只涉及一个来源时为该来源的显示路径；多来源时为去重显示路径用 `; ` 连接，超过四个后追加 `; (+N more)`；无来源信息时由组的 `file_path` 构成 |
| `query` | 规范查询文本（保留引号意图与分组，区间和区域已规范化） |
| `source` | 仅当窗口只涉及一个文档来源时给出；普通文本叶不携带 |
| `mode` | `text`、`outline`、`literal` 或 `regex`；所有组一致时为公共值，否则取首组值 |
| `find` | 搜索描述；仅当所有组的搜索条件完全一致时给出 |
| `hints` | 顶层提示，如无匹配的 Glob 表达式 `(No files matched: …)` |
| `notes` | 结构化注记，每项带从 0 开始的 `group` |
| `totalLines` | 各组 `totalLines` 之和，即当前窗口所列组的源行数，不是命中数 |
| `groups` | 组元数据数组，不含 `lines` |
| `lines` | 当前窗口的扁平行，每行带 `group` 指回 `groups` |
| `window` | `{ stop, next }`；`stop` 为 `end`、`window`、`limit`、`cap`，`next` 为 `{ resume }` 或 `null` |
| `sourceChanged` / `versionHistoryHelp` | 来源在会话已见版本之后变化时出现的一次性提示字段 |
| `documentDisclosure` | 根文档读取的 `Base` 头、`Explore` 与文档级注记已经在本会话披露过时出现 `compact`；该窗口省略 `Base` 头并抑制已披露的探索入口与文档级注记 |

| 组字段 | 语义 |
| --- | --- |
| `file_path`、`totalLines`、`hints` | 必填。组内局部行号的源行总数与提示；失败组的 `totalLines` 为 0 |
| `mode`、`find` | 与顶层不同或顶层无法统一时给出的本组呈现与搜索条件；`find` 含 `text` 或 `regex`、可选 `field`/`ignoreCase`/`normalize`/`raw` |
| `outline` | `true` 表示本组搜索匹配的是大纲条目 |
| `query` | 本组的规范阶段描述（省略路径），如 `lines 1`、`all | outline`、`rg -Fi --field formula 'SUM\('`；无阶段时为 `text` |
| `source` | 多来源视图中的来源证据（`SourceDto`） |
| `error` | `{ code, message }`；失败组无行、不覆盖任何源行；其余组继续交付 |
| `part`、`facts`、`explore`、`related`、`omitted`、`outside`、`showExtent` | 适用的单元位置、阅读事实、探索入口、关联资源、省略计数与越界/范围标记 |

- 行由 `number`（组内局部行号，从 1 开始）、`text`、`role`（`body`、`hit`、`context`、`outline`）和 `group` 构成；搜索行可带 `matchStart`/`matchEnd`（当前选区行号）、`forHit`（上下文行所指的命中行）、`cell`/`field`/`matches`（工作簿坐标与字段）以及 `unit`。同一组内行号严格递增；稀疏选区保留原始行号间隔。
- 失败策略：字面路径展开失败、语法/阶段/工具能力错误与未能建立来源清单的错误使整次调用失败；绑定后的单分支失败（无法解析、页区间起点越界、缺表、字段或投影不可用、普通文本不接受文档专属阶段等）写入该组的 `error`，其余组照常交付；超出末页的有限 `pages` 区间末端在绑定后截断。**全部任务失败且没有任何组时**抛出首个失败；`tasks` 为空（无可匹配来源）时返回 `DOCUMENT_NO_MATCHING_FILES`。Glob 无匹配在混合查询中记为 `hints`，不改变其他匹配来源的交付；搜索零命中是合法空窗口，`window.next` 为 `null`。
- URI 约束：`/versions` 版本清单接受纯文本读取并可用 `lines`、`limit` 选条目，不接受内容层、选页、区域、检索或大纲；`pages`、`range` 只能用在文档根或支持的工作表容器上，不能叠加到已绑定单元或终端叶；显式内容层或重算阶段与 URI 携带的基线冲突时在绑定后拒绝。

### 窗口、续读与游标

- `window.stop`：`end` 表示没有后续；`window` 表示字节预算、单元或分支边界；`limit` 表示显式行数已满；`cap` 表示组装后的响应达到 `readMaxBytes` 上限，加入下一分支会超限。`window.next` 是 `{"resume":"<token>"}` 或 `null`；模型文本最多出现一次 `Next: {...}`，程序直接传递 `window.next`。
- [cursor.ts](../../src/query/cursor.ts) 的 `QueryCursorStore` 是插件进程内的不可变检查点存储：容量 256，空闲 30 分钟回收（`QUERY_CURSOR_IDLE_MS`），按最近使用时间淘汰。检查点保存语法版本、规范查询、工作区、会话 ID、冻结的 `{branch, source}` 任务表、来源绑定（路径、规范地址、宿主目标键、宿主版本、文档修订号、版本固定标记）、当前任务与任务内续读位置、上一窗口的 `limit` 与无匹配表达式；不保存打开的文件句柄或来源内容。
- 游标由检查点内容的 SHA-256（base64url，前 12 字符）确定性地派生，输入相同则 token 相同，前进任务或改变 `limit` 产生新 token。同一有效游标可重复调用并返回相同起点，不消费游标；`limit` 省略时继承检查点中上一窗口的值，续读时显式传入只改变本次窗口的交付大小与游标（不改变起点），并成为后续省略 `limit` 的窗口继承的设置。
- 恢复时先核对工作区、会话与语法版本，再从检查点中的规范查询重新编译并比较规范文本；不一致、过期、未知或属于其他工作区/会话的游标返回 `DOCUMENT_RESUME_EXPIRED`，并建议不带 `resume` 重复原查询。随后重新绑定每个来源并复核宿主目标键、宿主版本、文档修订号和规范 URI；来源缺失或身份/版本变化返回 `DOCUMENT_SOURCE_CHANGED`，要求重新执行原查询。显式固定版本的 `docio://…/versions/N` 地址以该版本为绑定，不受宿主文件后续版本影响；未固定的地址还会在读取后复核文档修订号，因此读取器配方等派生版本变化同样按 `DOCUMENT_SOURCE_CHANGED` 拒绝旧续读。
- 来源冻结后新增文件不会插入当前清单；无匹配的 Glob 表达式列表随检查点保留以维持提示。窗口预算按整次响应核算：默认文本目标为 `documentReadBytes`（16 KiB），整体上限为 `readMaxBytes`（50 KiB），为组头、注记与完整 `Next` 预留空间；超出时缩小当前任务的窗口重试，无法容纳时以 `cap` 停止且不交付半个分支。
- 版本清单、显式历史版本、导出与失败调用不消费会话可见版本；只有最终实际交付的文本和图像由 `finalizeContent` 记账。

### `docio-image` 与图像批次

- `read_image` 通过同一编译器、来源展开和任务冻结执行。普通图片文件仅当整个查询只产生一个普通图片任务时转交宿主原生图片工具；多个普通图片，或普通图片与文档渲染图像混合时，以 `INVALID_ARGS` 整批拒绝。文档图像任务逐来源绑定版本，并共用同一渲染、来源授权与附件预算管线。
- 文档图像结果 `docio-image` 含 `kind`、`root`（首个来源的版本根）、`source`（首个来源）、`images[]`、`notes[]`，多来源时附 `sources`（至少两个去重来源，`source` 是其中之一）。单来源可选 `dpi`、`unitTotal`；每张图含 `resourceUri`、`image`（`attachmentRef`、`mimeType`、`width`、`height`、`bytes`、可选名称与原始尺寸、`observation`）和 `label`（格式、证据类型、单元/表/区域与背景）。来源变化时附 `sourceChanged`/`versionHistoryHelp`。
- 程序（PTC）中多张文档图像生成一张有序总览：`images` 只有总览图，`panels` 列出各原图 `resourceUri` 与 `caption`，此时不设顶层 `dpi`。原生调用逐张交付图像块。多来源总览的标题按来源消歧；`image-tool.ts` 为多来源设置路径摘要与 `meta.docio.sources`。
- 整批语义：任一任务绑定、渲染、页范围或预算失败都会在保存任何附件前拒绝整个调用。`imageLimits`（消息图数、消息总字节、单图字节）与 `maxImageBytes`、`maxImagePixels`、图像尺寸上限共同核算；声明页数、合并图像数、逐图尺寸和累计字节均在提交前检查。`dpi`、页码范围、`range` 与 `range *` 的语义及普通图片的限制详见 [图片与 Office 渲染路径](images-and-office.md)。

### `docio-export` 与批次

- `export` 对每个编译出的分支来源（已应用同来源列表的排除过滤）形成任务；多区域 `range` 与 `range *` 在批次中再拆成独立任务，`range *` 通过 `access.worksheets` 枚举普通工作表（不列图表页）。单个精确来源、单个分支、单个区域（或一个页集合）且未出现任何分组时，沿用既有文件/目录推断；排除词只过滤来源，不计入路径词或分支数，也不单独触发批次。Glob、字符类、花括号/序列、多路径、多分支、多区域 `range` 与 `range *` 产生批次。批次即使只有一个任务也使用新目录。
- 单任务返回 `docio-export` 的 `delivery: "file"` 或 `"directory"` 回执，带来源、格式、类别、表示、选区、`coverage`、`notes` 及文件/目录明细；`assets`、`evidence` 可传布尔值或独立目录路径。批次返回 `delivery: "batch"`：顶层有 `status`、`format`、`category`、`representation: "batch-directory"`、`selection`（规范查询）、`coverage`、去重后的 `notes` 与 `batch { directory, manifestPath, count, tasks[] }`，不含单一 `source`。每项 `batch.tasks[]` 含 `index`（从 1 起）、`entry`、`directory`、`source`（显示路径）、`format`、`selection`、`mainFile`、`status` 及适用的 `recalculated`/`pageCount`/`dpi`。
- 批次根写入 `manifest.json`：`kind: "docio-export-batch"`、`schemaVersion: 1`、`query`、`format`、`directory`、`count`、`tasks[]`。每个清单任务含 `index`、`entry`、`directory`、`source`（id、路径、显示路径、查询路径、格式、挂载、位置种类、版本/版本根/宿主版本）、`presentation`（`content`、`recalc`、`outline`、可选 `pages`、`range`）、`selection`、`representation`、`mainFiles`、`files`、`status: "complete"`、`options`（`dpi`、`assets`、`evidence`）与 `notes`。条目目录名为四位序号与清理后的来源名（如 `0001-report`），内部沿用既有主文件名、`assets/` 与 `evidence/` 布局。
- 批次中 `assets` 与 `evidence` 只接受布尔值；`assets: true` 与含 `outline` 的批次冲突。所有任务先在无写入的状态下准备并核验（含批次总制品字节），随后排他创建批次目录、逐件发布并写入根清单；任何准备失败不会创建目录，发布中失败回滚本次已写文件和目录，无法清理完时报告残留路径。`format`、`dpi`、`assets`、`evidence` 属于整次调用。细则见 [导出与文件提交](exports.md)。

### 展示、卡片与会话披露

- [read-card.ts](../../src/presentation/read-card.ts) 在元数据投影时从平铺行恢复各组，构造 DSH 阅读卡片的 `offset`、`lines` 和 `totalLines`。组内行号加上前面各组的总行数，保留稀疏选区的间隔。多组首行按需补页、幻灯片或工作表选区标记；`meta.docio.groups` 和交付模型保留每组的局部行号与 `mode`/`query`/`window`。普通文件保留语言提示。
- [client/index.ts](../../src/client/index.ts) 在 `tool.call.images` 声明存续期间注册 `tool.call.toolview` 的 `read` 项。原生文本行使用卡片元数据，回放仅有分组数据的记录时按同一规则还原窗口。成功且含图片块的记录在展示副本中使用 `read_image` 调用名，由原生图片行校验附件，通过 `conversation.images.content` 和会话提供的加载器展示。会话记录保持原调用名。
- 文本输出默认按 `documentReadBytes`（16 KiB）选取窗口，整体响应受 `readMaxBytes`（50 KiB）约束。`host/session-disclosure.ts` 按细粒度语义事实（文档级头信息、`Explore` 入口、文档级告警、工作簿公式图例、已见版本号、已见行范围与已见图像 `(mount, version, route, dpi)`）追踪会话可见状态：在挂载真实 `Session` 时增量同步 `session.deriveMessages()` 与 `surface.contentGeneration`（自动适配分叉、恢复、压缩替换及策略改写），并通过 `finalizeContent` 钩子在最终模型可见文本与图像块交付后确认记账。分组正文按实际交付的资源地址与行号并集记录，搜索和大纲片段独立于正文已读范围（PTC 嵌套子调用 `exec.parent !== undefined`、错误结果与被剥离图像块的拦截结果不记账）。
- 当同来源、同版本、同页/对象且渲染 DPI 不低于默认 `renderDpi` 的图片仍在模型可见上下文中时，阅读和导出结果中的自动看图告警省略重复的 `read_image` 催促（多页聚合仅建议尚未查看的页码）且 `(Related: ...)` 跳过已可见图片引用；显式看图请求仍按请求交付。搜索（`presentation/search.ts`）与大纲（`presentation/outline.ts`）复用冻结叶行号与字节预算；整篇搜索命中在模型可见文本中按可靠单元分组输出括号单元头（如 `(slide 138)`、`(page 4)`、`(sheet 2 "...")`），查询作用域覆盖告警（`SEARCH_UNREAD_SHEET_MATCH`、`SEARCH_SCANNED_SHEETS`、`SEARCH_WORKBOOK_PROJECTION`）按当前查询独立披露。
- 图片查看先经 `assertImageRoute` 核对当前模型 `inputModalities` 含 `image`（不支持图像输入时返回 `MODEL_DOES_NOT_SUPPORT_IMAGES`），单消息图片数量与总字节遵循宿主附件服务 `imageLimits`，单张图片同时受 `maxImageBytes` 与 `maxImagePixels` 约束，超限整体拒绝，再通过 `attachments.saveImages` 批量提交持久化附件（无裁剪的受支持源图尽量保留原始字节）。
- 图片交付按未编号标签与相邻的非空图像附件核对，记录可见实例、源版本及由归一化尺寸折算的 DPI。概览与单页分开处理。原生 `read_image` 多图输入逐图标注；程序调用的单图绑定对多图批次生成一张有序总览，`panels` 记录各原图 URI 与标签；单图沿用普通交付流程。隐藏幻灯片按编号合并，工作表隐藏信息随表名显示。
- 工具与配置说明、窗口提示、图片注记、导出提示与宿主错误文案省略末尾句号，多个句子之间保留分隔。PDF 诊断消息也省略末尾句号。诊断文本的展示处理限于生成的说明，正文行、路径、参数值和结构化证据按各自的数据规则交付。
- 三个工具的 `isConcurrencySafe` 均返回 `false`，因为查询会在冻结前展开为多个来源和版本，宿主调度保持保守；`read` 与 `read_image` 另外校验扩展参数 schema。三者都提供基于查询文本或续读状态的 `presentCall` 卡片标题。
- [read-disclosure.ts](../../src/host/read-disclosure.ts) 在最终预算确定后记录窗口预期正文和附属说明。交付确认按规范地址核对实际消息的编号行与未编号提示，查找、目录及复述上下文独立处理。[disclosed.ts](../../src/presentation/disclosed.ts) 展开合并提示及共享单元的编号。会话最多保留 512 个提示键，按版本和范围重用。根资源序列视图按文档级读取参与会话披露：首次交付包含 `Base` 头、`Explore` 与文档级注记，后续窗口设置 `documentDisclosure: "compact"`，省略 `Base` 头并抑制已披露的探索入口和文档级注记；压缩、分叉或版本变化后按会话实际可见状态重新披露。`compact` 窗口缺少 `Base` 头时，交付确认仍按检查点中的挂载、版本、路由与提示回执记录已见 `Explore` 和注记。分页、工作表与范围等子叶视图保留各自的组头或 `Base` 头，不消耗根文档头信息披露；根资源的搜索与大纲读取参与文档级头信息披露，但不产生正文 `Explore` 入口。

## 来源授权与版本提示

- 普通文本经服务注册表取得 `workingDirectory` 服务并使用其 `ensure` 解析会话目录；未挂载该服务时回退到会话头记录的工程目录。经 `ctx.fs.resolve` 解析目标后，每次读取调用一次 `ctx.fs.stat` 检查文件类型并按大小选择读取方式。缺失时发出 `fs/observed` 的 `absent` 事件。读取与结果校验成功后，使用这次查询的版本发出 `present` 事件，供宿主编辑与写入策略使用。查询的来源展开只调用 `ctx.fs.resolve/stat/lstat/listDir`，不直接访问文件系统。

- `host/source.ts` 通过 `ctx.fs.resolve/stat/readByteRange` 构造有界只读 `Source`，提供 1 字节内容鉴权探针 `authorizeContent`（读取第 1 字节并复核 `stat` 版本与大小），`targetKey`、执行世界标识（优先取宿主 `ctx.fs` 命名空间，默认 `dsh-local`）与会话 `scope`（PDF）共同标识来源；OfficeKit 输出归属 `outputOwner` 在挂载 `subagents` 服务时通过 `subagents.rootOf()` 解析根会话 ID，无服务或 `UNAUTHORIZED` 时回退调用会话 ID。来源身份、版本与路径在查询冻结、续读复核与任务完成后分别核验。

- 源字节变化后，各会话按自身已见版本独立判断并在首次看到新当前版本时于 `<content>` 首行输出变更提示 `(Note: The document content has changed)`（首次提示时附 `query=<versions URI>` 的版本清单用法一行），由文本、搜索、大纲和图像读取经 `finalizeContent` 确认交付后记录已见版本并消费；`/versions` 列表、显式 `/versions/N` 历史读取、导出、被拦截/改写响应与失败调用不消费。

- 所有文档调用异常统一经 `host/errors.ts` 的 `toHostError` 归一为 `HostDocumentError`（单行且 `<= 600` 码点，详细诊断在 `diagnosticDTO` 中）或宿主原生 `FsError`。查询语法与静态校验错误通过 `host/query-args.ts` 的 `toQueryHostError` 转为带字符范围的 `INVALID_ARGS` 或 `DOCUMENT_SOURCE_NOT_FOUND`。

插件设置 `recoveryMode` 可选 `strict`（默认）和 `heuristic`。启发式模式还处理未决字符、PDF 双栏顺序和行内图形、演示稿几何连线与跨框检索，以及电子书大纲摘录。导航从冻结资源取得对应版本的模式。
