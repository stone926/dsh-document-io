# 资源、阅读视图与交付窗口

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 统一查询编译、来源展开与续读游标 | [query/compile.ts](../../src/query/compile.ts)、[query/parser.ts](../../src/query/parser.ts)、[query/format.ts](../../src/query/format.ts)、[query/sources.ts](../../src/query/sources.ts)、[query/tasks.ts](../../src/query/tasks.ts)、[query/plan.ts](../../src/query/plan.ts)、[query/cursor.ts](../../src/query/cursor.ts) | [query-syntax.test.js](../../test/query-syntax.test.js)、[query-compile.test.js](../../test/query-compile.test.js)、[query-sources.test.js](../../test/query-sources.test.js)、[search-flags.test.js](../../test/search-flags.test.js)、[query-read.test.js](../../test/query-read.test.js) |
| 资源协调、绑定与版本索引 | [document-resources.ts](../../src/document-resources.ts)、[resource-binding.ts](../../src/resource-binding.ts)、[resource-index.ts](../../src/resource-index.ts)、[version-list.ts](../../src/version-list.ts)、[embedded-office-resources.ts](../../src/office/embedded-office-resources.ts) | [resource-lifecycle.test.js](../../test/resource-lifecycle.test.js)、[alias-revisions.test.js](../../test/alias-revisions.test.js)、[version-list.test.js](../../test/version-list.test.js)、[virtual-resource-system.test.js](../../test/virtual-resource-system.test.js) |
| 阅读事实、语义告警与窗口候选 | [reading-facts.ts](../../src/reading-facts.ts)、[reading-semantics.ts](../../src/reading-semantics.ts)、[resource-issues.ts](../../src/resource-issues.ts)、[reading-navigation.ts](../../src/reading-navigation.ts)、[resource-window.ts](../../src/resource-window.ts)、[resource-projection.ts](../../src/resource-projection.ts) | [core-facts.test.js](../../test/core-facts.test.js)、[core-facts-regressions.test.js](../../test/core-facts-regressions.test.js) |
| PDF 原生文字提取与页级路由 | [pdf-worker-client.ts](../../src/pdf/pdf-worker-client.ts)、[pdf-worker.ts](../../src/pdf-worker.ts)、[pdf-resources.ts](../../src/pdf/pdf-resources.ts)、[pdf-reading-artifact.ts](../../src/pdf/pdf-reading-artifact.ts)、[pdf-native-*.ts](../../src/pdf/pdf-native-extraction.ts)、[pdfium-engine*.ts](../../src/pdf/pdfium-engine.ts) | [pdf-document-reading.test.js](../../test/pdf-document-reading.test.js)、[pdf-native-projection.test.js](../../test/pdf-native-projection.test.js)、[pdf-native-service.test.js](../../test/pdf-native-service.test.js)、[pdfium-public-reading.test.js](../../test/pdfium-public-reading.test.js) |
| 文本视图、检索与来源映射 | [plan.ts](../../src/view/plan.ts)、[reading.ts](../../src/view/reading.ts)、[resources.ts](../../src/view/resources.ts)、[project.ts](../../src/view/project.ts)、[context.ts](../../src/view/context.ts)、[find.ts](../../src/view/find.ts)、[search.ts](../../src/view/search.ts)、[search-projection.ts](../../src/view/search-projection.ts)、[search-window.ts](../../src/view/search-window.ts)、[outline.ts](../../src/view/outline.ts)、[result.ts](../../src/view/result.ts) | [reading-view.test.js](../../test/reading-view.test.js)、[document-selectors.test.js](../../test/document-selectors.test.js)、[search-flags.test.js](../../test/search-flags.test.js)、[query-read.test.js](../../test/query-read.test.js) |
| 文件行流与窗口交付 | [host/text-resource.ts](../../src/host/text-resource.ts)、[host/query-read.ts](../../src/host/query-read.ts)、[presentation/reading.ts](../../src/presentation/reading.ts)、[presentation/view-window.ts](../../src/presentation/view-window.ts)、[presentation/view.ts](../../src/presentation/view.ts) | [query-read.test.js](../../test/query-read.test.js)、[host-contract.test.js](../../test/host-contract.test.js)、[presentation-navigation.test.js](../../test/presentation-navigation.test.js)、[reading-view.test.js](../../test/reading-view.test.js) |

## 来源绑定与版本寻址

- 文档以文件名别名挂载（`docio://<alias>/<route>`，默认叶为 `reading.txt`）；同工作区内按 `sourceIdentity` + `world`（PDF 另含 `scope`）分配别名，同名文件以父目录或序号消歧。
- 每个公开别名维护递增整数版本并指向对应的私有 mount：
  - 当前别名定位最新版本。普通文档窗口的 `Base` 使用 `docio://<alias>/versions/<N>`，正文中的相对地址以这个版本为根。版本清单使用挂载级地址。
  - `docio://<alias>/versions` 分页列出已提交版本（含状态、触发原因、观测时间、字节大小、短 SHA-256、单元计数与版本根 URI），仅做来源权限探测与索引读取，不触发解析。
- 绑定状态包含阅读配方（`ReadingRecipe`：`version` 为构建产物指纹、行宽、`renderDpi`、恢复模式、`grid`与解析后端指纹）。从原路径或当前别名访问时，模式切换登记下一版。旧版入口按冻结的配方派生内容，窗口从首次阅读起便返回带版本号的续读地址。
- 演示稿、Word 与 XLSX 中的嵌入 Office/PDF 文档（支持 `pptx`、`ppt`、`docx`、`doc`、`xls`、`xlsx`、`pdf`，含 `Ole10Native`、`Package` 与 CFB `CONTENTS` 流解包）挂载在 `<parent>/embedded/<name>`，递归深度受 `maxEmbeddedDepth`（默认 `4`）控制，在 `parseResourceUri` 与提取层共享校验，访问时重新授权最外层来源。嵌入别名按 `L1 原文件名 → L2 包内文档标题 → L3 宿主对象非默认标题 → L4 非默认工作表名` 依次选取，由成对箭线组成且缺少源名称的 Word 图件采用 `paired-arrows.doc`。其余无有效语义名的对象使用首次内容的 6 位短指纹；挂载前做大小写不敏感重名检测，不重名直接挂载，重名追加自增序号（`-2`、`-3`），并在注册表持久化 `identity → alias` 指针，同一嵌入件后续内容变化时沿用原挂载别名递增版本号而不重命名。
- `parseResourceUri` 将合法 URI 归类为三级节点（Level A 文档/版本/嵌入/基线根、Level B 结构单元/对象容器、Level C 终端叶），折叠路由段多余连续斜线，并对 `<mount>` 中的未编码空格与括号执行幂等重编码匹配；图像叶多 DPI 变体按 `dpi` 保存在 `ImageResource.variants` 中，公开路由统一为规范 `<base>/image.png`。
- `docio://<mount>[/embedded/<child>…][/versions/<N>][/<sourceBasis>][/<contentBasis>]/<route>` 中的版本号绑定最近的挂载。工作簿的 `sourceBasis` 为 `recalculated`，`contentBasis` 可为 `hidden` 或 `all`（反序写法在解析时自动规范化为 `<sourceBasis>/<contentBasis>`）。`versions/<N>/embedded/<child>` 进入子挂载时重新确定版本，子路径可显式指定版本号。已挂载的嵌入文档以子文档版本根作为正文地址，配对预览使用父挂载的图片短地址。`embedded` 和 `media` 默认选择 `index.txt`。Word 布局页的生成图像引用使用 `layout/pages/<N>`，源文字沿用原始内容。幻灯片的普通图形在存在连接、端点记录或连线自带文字时提供 `slides/<N>/relations.txt`。同位置的独立标签由图的编号与引号区分。单元与基线根默认选择 `reading.txt`，图像视图选择 `image.png`。表格与图表默认选择 `reading.txt`，公式选择 `latex.txt`。
- 文档存在隐藏内容（如 Word 隐藏文字/绘图/删除修订、PPT 隐藏幻灯片/隐藏形状/遮挡形状、Excel 隐藏表/隐藏行列/筛选行/隐藏绘图、PDF 非扫描页 `Tr=3|7` 不可见文字/OCG 关闭图层/隐藏表单与注释、Ebook 静态隐藏块与非线性章节）时，默认 `visible` 阅读首屏输出 `(Hidden: … · add stage hidden)`，默认搜索 0 命中时提示追加 `hidden` 阶段；未覆盖的工作表以 `add stage all` 或 `add the stage range …` 提示。也可直接读取 `docio://<alias>/hidden` 或 `/all` 地址。PDF 扫描页 OCR 层与被正文引用的 EPUB3 弹窗脚注保留在 `visible` 视图中。
- 持久化注册表目录（`.agents/docio/resources`）由 `ResourceRegistry` 按 `cacheMaxBytes`（默认 `2 GiB`，`0` 关闭）执行增量 LRU 回收：超出容量时跳过加锁及当前受保护的 mount 并淘汰最久未使用的 `r_<hex>` 目录（保留 `id-*`/`claim-*` 语义别名指针），后续访问已淘汰来源的原路径时自动重建新 mount。

## 文本查询的执行

### 编译、分组与规范化

- `parseQuery` 由 `lexer.ts` 给出的词法单元构造带 UTF-16 范围的 AST；`compileQuery` 在没有任何文件访问前完成语法、阶段顺序、工具能力、静态参数和正则校验。阶段顺序固定为 `recalc` → `visible`/`hidden`/`all` → `outline` → `pages`/`range` → `lines` → `rg`，每栏至多一次，`rg` 为终点；未知选项、重复或冲突的 `rg` 选项、无效区间、无效工作表引用和无效 RE2 正则都带出错阶段或词的范围。阶段展开上限为 4096 个分支。
- 分组按书写顺序展开为 `CompiledBranch`：顶层 `A; B` 依次消费；`(A; B) | S` 令 S 分别作用于两条分支；`X | (S; T)` 在每个输入上依次执行 S、T，顺序为 `X1/S, X1/T, X2/S, X2/T`。分组在选区右侧时，有限的 `pages` 区间先拆成逐页输入、含多个显式区域的 `range` 先拆成逐区域输入，得到 `1/x, 1/y, 2/x, 2/y`；左侧分组保持臂优先（`1/x, 2/x, 1/y, 2/y`）。开放页界与 `range *` 保持单个输入，直到绑定来源后才确定叶数。
- `format.ts` 生成规范查询：单空格、` | `、`; `、`(arm; arm)`、规范化区间与工作表区域（`$A$1:B2` 归并为 `A1:B2`，同一 `range` 内的完全重复区域去掉）、`-Fi`、`-C N` 或 `-A`/`-B`、`--field` 与最小引号。`parseQuery(formatQuery(ast))` 保持路径的引号与通配意图、模式、选项、作用域与顺序。规范文本存入 `docio-view.query`，也是游标重新编译时比较的依据。
- `compile.ts` 保留正项路径词、按来源列表归组的排除词、`sourceList` 身份和阶段范围，供错误定位、展开过滤与后续去重使用；`plan.ts` 从编译分支构造共享 `ViewPlan`，其 `operation` 为 `text`、`outline` 或 `rg` 的字面/正则匹配器，`selector` 为资源、页或工作表选区，`lines`、`field`、`before`/`after`、`recalculate`、`content` 与 `outline` 标记一并传递。`parseIntervals` 与 `mergeRanges` 将编号列表归并为升序闭区间：`-M` 从 1 开始，`N-` 延伸至末尾。显式选页使用页内行号，显式工作表或矩形使用对应叶的行号；整篇查询的行号来自整篇正文。

### 路径与来源展开

- [sources.ts](../../src/query/sources.ts) 通过宿主 `ctx.fs` 的 `resolve`、`stat`、`lstat`、`listDir` 处理路径词，不直接访问文件系统；[path-pattern.ts](../../src/query/path-pattern.ts) 在不访问文件系统的前提下解析模式与花括号。精确路径、`file://` URI 和精确 `docio://` URI 是单来源；普通路径的未引用片段支持 `*`（段内零个或多个码点）、`?`（一个 Unicode 码点）、整段 `**`（零级或多级目录）、段内连续 `*`（等价于普通 `*`）、`[...]` 字符类（成员、按 Unicode 码点的范围、`[!...]`/`[^...]` 否定及 `]`/`-`/`[` 的边界规则）、递归/嵌套花括号枚举（含空备选、顶层逗号优先）、数字与同大小写 ASCII 字母序列（`{01..03}` 端点补零、`{5..1..2}` 反向/步长），以及多个花括号组之间的笛卡尔积（左侧组变化较慢）。引号片段内字符保持字面，未引用字符才参与模式；只有完整合法的字符类、花括号和序列成为元语法：未闭合 `[` 从该 `[` 到所在路径段末尾按字面（其中的 `*`、`?`、`{` 不再触发模式），有闭合但非法的字符类整段字面，无顶层逗号且非合法序列的平衡 `{...}` 整段字面（内部的 `*`、`?`、`[`、`{` 不再触发模式），错配或未闭合花括号按字面。整词全部引用时按字面路径解析，包含 `* ? [ {` 的字面路径不存在时在 `Source not found` 上追加引号用法提示。
- [path-exclusions.ts](../../src/query/path-exclusions.ts) 识别并编译每个来源列表的排除词：路径词解码后的首个未引用字符为 `!` 时成为排除词，其余位置 `!` 字面；`!!name` 排除字面名 `!name`，`'!'...`、`'!name'` 与 `./!name` 仍为正项。排除词与同列表全部正项一起编译，按与正项相同的路径模式（`*`、`?`、`**`、字符类、花括号枚举/序列、引号、相对 cwd 的词法规范化、绝对路径、宿主大小写与点规则）匹配候选的规范化绝对显示路径；不遍历文件系统、不要求路径存在，也不产生来源。过滤发生在正项展开后、`recordSource`、去重与 1024 来源计数之前，被排除匹配不占来源预算，但目录遍历仍计入 20000 项目预算；`docio://` 来源不受影响。每列表最多 64 个排除词、每词最多 4096 个码点；只有排除词、去掉 `!` 后为空或超限都在文件访问前报静态错误。`read`、`read_image`、`export` 与续读只看到过滤后的来源；全部正项被排除时 `read`/`read_image`/`export` 按无匹配处理。
- 目录遍历从第一个模式段之前的固定前缀开始；通配符默认跳过以点开头的路径段，显式点前缀可选中。模式段和字面段的名称比较遵循宿主文件系统的大小写语义：在可判定为忽略大小写的主机上按大小写折叠匹配，否则精确匹配。递归不跟随目录符号链接或联接点，并以祖先目标的 `targetKey` 检测环。目录项只用于遍历，匹配只收集普通文件。匹配按统一分隔符的码点序排序（与区域设置无关）；同一路径表达式内按宿主目标键或规范 `docio://` 地址去重，保留首次出现。
- 一次展开上限为 1024 个来源、20000 个目录项、4096 个花括号备选与 16 层花括号嵌套；排除不占来源预算，遍历成本仍计入。超限、静态排除错误、非法 URI 与不可读目录分别返回带路径词范围的 `QUERY_TOO_MANY_SOURCES`、`QUERY_TRAVERSAL_LIMIT`、`QUERY_SOURCE_INVALID_PATTERN`、`QUERY_SOURCE_INVALID_URI`、`QUERY_SOURCE_UNREADABLE`。字面路径不存在或不是普通文件返回 `QUERY_SOURCE_NOT_FOUND` / `QUERY_SOURCE_NOT_FILE`；通配模式无匹配不报错，而是返回 `empty: true`。
- `pages` 的有限区间在绑定每个来源后按该来源实际页数截断超出末页的部分；起点超过实际页数的区间仍报 `DOCUMENT_PAGE_OUT_OF_RANGE`。`read` 的序列视图、`read_image` 的页渲染和 `export` 的页导出共用这一按来源截断规则；开放页界 `N-` 按实际末页解析。
- [tasks.ts](../../src/query/tasks.ts) 按分支顺序把已应用同列表排除过滤的来源冻结为 `{branch, source}` 任务。同一 `sourceList` 内，阶段序列相同且解析到同一目标键的后续路径词被去重；同一路径词上显式写出的多个分支（如 `a.txt | (lines 1; lines 1)`）和不同来源列表中的相同来源分别保留。`read` 将无匹配表达式记为 `(No files matched: …)` 顶层提示或 `DOCUMENT_NO_MATCHING_FILES`；`read_image` 与 `export` 只要任一模式无匹配就整批拒绝。
- 冻结任务时对每个来源调用 `resolveReadSource`，得到授权后的显示路径、规范地址、目标键与版本；绑定错误按来源记录，在 `read` 中成为对应组的 `error`，在图像与导出中拒绝整批。`read` 另把每个任务译成单分支 `ReadRequest`：普通文本经 `withTextResource` 提供文件叶，文档经 `withDocumentView` 在 `WorkspaceServices.withReading` 的一次来源快照与版本绑定中访问 `DocumentAccess`。

### 绑定、选区与视图计划

- `withDocumentView` 按视图所需的数据打开资源：单叶连续正文使用 `WindowCandidate`，单叶字面搜索和大纲使用 `FrozenReading`；查询读取始终传入 `preferSequence: true`，因此即使只有单一来源或单一组，也经多叶序列窗口由 `planViewWindow` 生成 `docio-view`。组合视图通过 `WorkspaceServices.withReading` 在一次来源快照与版本绑定中访问 `DocumentAccess`。页数取自绑定状态或首个选中单元；工作簿以 `resolveWorkbookSelections` 解析选区，`xlsx/xlsx-areas.ts` 按实际占用范围闭合开放行列；单个带表名的固定选区可直接绑定。各叶按页序、幻灯片序或工作簿顺序打开。Word 页号对应 `layout/pages/N/reading.txt` 的排版文字层。
- 绑定后的 URI 决定继承属性：`recalculated/` 设置重算来源，`hidden/` 与 `all/` 设置内容层；显式 `content` 与 URI 基线冲突时拒绝。`/versions` 清单只接受纯文本读取及 `lines`/`limit`；`pages` 与 `range` 只能用于根或支持的工作表容器，叠加在单元或终端叶上会被拒绝。`range` 在工作表引用解析器中规范成具体选区；`range *` 通过 `access.worksheets` 枚举全部普通工作表（含隐藏与 `veryHidden`，跳过图表页），隐藏表与隐藏行列保留来源标记。
- `rg` 的 `--field` 先解析字段目标：工作簿按 `value`、`formula`、`comment`、`link` 过滤单元格片段；PDF、Word 与演示稿的 `comment`/`link` 绑定到各自的字段资源叶，`lines`、命中与上下文使用该叶的行号。`outline` 与 `--field` 互斥。
- 普通文本通过 `withTextResource` 提供一个文件叶。已知大小不超过 `readMaxBytes` 时调用 `fs.readText`，其余由 `fs.streamText` 解码。行按 LF 划分，移除行尾 CR，最后一个换行符后不额外生成空行。窗口满后继续计数，正文预览受 `readMaxLineLength` 约束，搜索输入单行受 `maxArtifactBytes` 约束。

### 检索、增强与上下文

- `rg` 默认按区分大小写的 RE2 正则执行（RE2JS 左端最长匹配），并对被搜索文本启用增强；`-F` 切换为字面比较，`-i` 忽略大小写，`-Fi` 规范化为 `-Fi`，`--raw` 关闭增强。增强包括 NFKC 归一化、排版控制字符清理、软断行连接、中文连续拼接、拉丁文本间距与有依据的断词恢复，以及注音、格内换行和转义换行等阅读变体；`--raw` 保留主投影字符并关闭这些连接与变体。正则表达式源码保持原样编译，不参与 NFKC，避免全角字符变成元字符；增强作用于文档投影文本。
- 字面比较使用分别可控的大小写折叠与 NFKC 键：`-Fi --raw` 只做大小写折叠，`-F --raw` 使用原字符；正则的大小写由 RE2JS 标志控制。模式解码后长度为 1 至 200 个 Unicode 码点，引号内空白保留。
- `createSearch` 产生带行号和跨行终点的命中。`search-window.ts` 在相邻可连接行之间以 LF 构造有界输入，至多覆盖 16 行；`search-projection.ts` 提供字符映射、排版清理、原文变体和来源位置。命中返回原文行号、跨行终点与可用的单元格和字段；同一行的多格、多字段命中只交付一次，`matches` 保留全部坐标与字段组合，归一化变体的重复匹配去重。普通文件按需保留跨行候选与前文预览，候选输入受 `maxArtifactBytes` 约束。文件大纲提取以一至六个 `#` 开头的 Markdown 标题。
- 文档内成对美元符号中的 LaTeX 命令可按[原符号](../../src/view/search-math.ts)匹配，命中范围映射到显示行中的命令，原文字面匹配优先。同一来源块的自动续行可共同确认公式定界符。连续的 Unicode 上下标同时接受 `A₁`、`A1` 和 `A_1` 或 `A_{1}` 形式的字面搜索。时序、连接图、书签的每条无前缀记录单独成块，自动续行合读。
- 每次进入新文件、资源叶、分支、离散行范围的空隙或既有结构边界时重置匹配状态；不得跨页、跨文件、跨分支或跨独立单元格借行。`ContextExpansion` 从完整命中跨度两端计算前后文，合并重叠窗口，命中优先于上下文；扩展不越过选区、分支、文档单元或备注块边界。`-A`/`-B` 可不同，`-C` 为两侧对称；上下文行带 `role: "context"` 与所指命中行 `forHit`。窗口切开跨行命中时，恢复后只交付尚未交付的行。
- 搜索范围覆盖告警（`SEARCH_UNREAD_SHEET_MATCH`、`SEARCH_SCANNED_SHEETS`、`SEARCH_WORKBOOK_PROJECTION`）按当前查询独立披露；未覆盖的工作表与隐藏内容以 `Add the stage range …`、`add stage all` 等阶段提示说明。

### 大纲投影与大纲检索

- [outline.ts](../../src/view/outline.ts) 的 `createOutlineEntries` 从 Word 标题、书签、PDF 页结构、演示稿页、工作表/电子书单元及页或表位置生成大纲条目；条目保留原行号作锚点和完整未截断文字，展示文字按 `ENTRY_CHARACTERS` 截短。Word 无结构阅读以 `[Body]` 摘要作为条目；纯图页在可用 `read_image` 时显示 `read_image(query="… | pages N")`，否则为 `[visual-only page]`；单元前缀、摘录标签等生成提示属于投影文本。条目另带只含有来源文字的检索文本，由源标题、书签与结构名称组成。
- `outline` 作为阅读投影时返回 `role: "outline"` 的条目；`lines` 按锚点原始行号筛选条目；`pages` 在 PDF 与演示稿上按单元跨度筛选条目并保留对应页标；整份大纲的前十项用 `limit=10`。`outline | rg` 把所选条目视为检索序列，显示文字截短在匹配之后进行；匹配只读取条目的来源检索文本，完整的源标题、书签和结构名称可以命中，合成的 `[Body]`、`[page N]`、`[section N "…"]` 前缀、导航占位或正文摘录不参与匹配；命中行保持 `role: "hit"` 与锚点行号，上下文按相邻的所选条目扩展，不越过选区空隙。`outline` 与 `--field` 互斥。
- 大纲导出复用同一份冻结条目（见 [导出与文件提交](exports.md)）。

### 窗口组装、错误与续读

- [query-read.ts](../../src/host/query-read.ts) 按冻结任务顺序逐任务消费窗口：每个任务在剩余 `limit` 与 `readMaxBytes` 预算下运行，组装后按完整渲染字节复核；放不下时缩小当前任务的窗口重试，仍超限则在加入该分支前停止并记 `stop: "cap"`。组头、提示与完整 `Next` 计入预算。跨任务的结果按组保留，组失败不阻止后续任务。
- 窗口规划器 `planViewWindow` 合计各叶的行数并按完整 UTF-8 响应复核字节预算。返回的 `lines` 保存原行号、角色和适用的单元、跨行、上下文归属及来源组索引。工作簿搜索按行计数。`cell` 和 `field` 标识首个命中，多命中行的 `matches` 按顺序记录所有不同的坐标与字段组合。单行独立命中沿用正文行号及标题中的查询字段；每行单命中、连续、同字段且坐标单调相邻时可合并为区间。
- 最终 `docio-view` 的 `path` 是来源摘要；`query` 是规范文本；`mode` 与 `find` 在全部组一致时提升到顶层，否则仅各组保留；`totalLines` 为组源行数之和，`lines` 带 `group` 索引，`notes` 带 `group`；顶层 `source` 仅单来源文档视图提供；`hints` 汇总去重后的提示。`window.stop` 为 `end`、`window`、`limit` 或 `cap`，`window.next` 为 `{"resume":"…"}` 或 `null`。
- 全部任务失败且没有组时抛出首个错误；部分失败保留成功组并在失败组写 `error: { code, message }`（组无行、`totalLines: 0`）。普通文本分支中的文档专属阶段（如 `pages`、`range`）按分支失败处理。零命中搜索是合法空组，`next` 为 `null`；整次没有匹配来源则抛 `DOCUMENT_NO_MATCHING_FILES`。
- [cursor.ts](../../src/query/cursor.ts) 在插件进程内按 256 项容量与 30 分钟空闲期保存检查点，token 为检查点 JSON 的 SHA-256 base64url 前 12 字符。检查点含规范查询、工作区、会话、冻结任务、来源绑定（路径、规范地址、目标键、宿主版本、文档修订号、版本固定标记、绑定错误）、当前任务与任务内 `subResume`、上一窗口的 `limit`、无匹配表达式。相同检查点得到相同 token；重放不消费，前进生成新 token。恢复时先核对工作区/会话与语法版本，再重新编译规范查询并比较文本，接着逐来源复核目标键、宿主版本、文档修订号与规范 URI；显式固定版本的地址不随宿主文件后续版本失效，未固定地址在读取后还核对当前文档修订号，因此读取器配方等派生版本变化也以 `DOCUMENT_SOURCE_CHANGED` 拒绝旧续读。`limit` 省略时继承上一窗口值；续读时显式传入只改变本次交付大小（不改变起点），并成为后续省略 `limit` 窗口继承的设置。过期、未知、跨工作区或跨会话、语法不兼容与规范查询变化以 `DOCUMENT_RESUME_EXPIRED` 拒绝并建议重跑原查询；来源缺失或版本/身份变化以 `DOCUMENT_SOURCE_CHANGED` 拒绝。
- 默认长 PDF 读取（达到 `pdfFirstPageThreshold` 且不超过 `maxDocumentPages`）的首个窗口由单分支管线把内部计划切换为 `pages 1-` 并按页填充字节窗口；其内部延续被保存在检查点中，恢复时按同一分页计划继续交付物理页。显式 `lines`、搜索与大纲仍使用全文行号。任务内延续的重放规则（回看后文半径与跨行跨度、只交付未交付行）沿用单分支管线。

## 模型可见的窗口文本

- [footer.ts](../../src/presentation/footer.ts) 将各类结果的 `window.next` 渲染为单行 `Next: {...}`。公开查询结果携带 `{"resume":"…"}`；单叶中间结果的 `resourceWindow`/`continuation` 可生成带版本化叶地址、页、内容层、行区间与 `find` 的内部对象，但只存入检查点而不直接暴露。显式 `limit` 贯穿续窗；省略时沿用字节目标或检查点中的上一窗口值。JSON 字符串内的行分隔符和方向控制字符使用 Unicode 转义，解码后保留原查询。
- [view.ts](../../src/presentation/view.ts) 根据 `ViewResult` 渲染 `<path>`、`<type>` 与 `<content>`：单来源文档输出 `Base` 头和 `(Source …)` 标记，`documentDisclosure: "compact"` 的根文档窗口省略已披露的 `Base` 头；多来源或组间阶段不同时按 `来源 · 阶段 · 单元` 输出组头；根文档可见首窗在存在隐藏层时输出 `(Hidden: … · add stage hidden)`；失败组输出 `(Error: …)` 且不输出行；空组显示无命中、无大纲或未选中行的说明与源行总数；`Next:` 只出现一次。
- [view-address.ts](../../src/presentation/view-address.ts) 以 `Base` 标明版本根。单叶使用同行短地址，分组的 `Source` 给出各叶的相对路径，版本清单使用挂载级地址。多页读数在标题标明总页数。工作表编号和范围保留在地址中，名称和可见性在首行标记或地址处出现一次。电子书根正文的行窗首遇开头时显示章节总数，标题与当前章节标签相同的窗口仅标章节编号。空结果按单元与原因汇总。
- [view-window.ts](../../src/presentation/view-window.ts) 按实际交付行选择注记，区分越界行与无命中。各叶完成局部预算选择后，[view-hints.ts](../../src/presentation/view-hints.ts) 把相同路径结构和摘要的导航入口、各页数量相同的诊断入口合并为路径模板和确切编号集合。单个入口使用具体地址。`issues.txt` 按问题代码、影响、参数和具体原因汇总相符的位置。条目有示例地址时，清单在核对地址语法后列出相对路径。没有页、工作表、章节、行或示例地址的条目以 `scope unverified` 标识。
- [notes.ts](../../src/presentation/notes.ts) 依据单元类型、风险及参数聚合同类问题。PDF 大图覆盖页共用稀疏文字说明，覆盖率齐全时给出同一数值或最小至最大值。页内标记保留各页覆盖率和图片地址。多种字符解码问题按实际共同出现的页面合并。
- [note-lines.ts](../../src/presentation/note-lines.ts) 保留每种原因的影响范围。[image-guidance.ts](../../src/presentation/image-guidance.ts) 从实际单元编号中排除会话内分辨率足够的图片，合并余下范围，按默认建议上限、插件配置及宿主单次图片上限的最小值给出一条 `read_image` 建议（作用域无可用 `read_image` 时省略动作建议）。超出上限时标明首批。供阅读的位置摘要和可执行页选分别生成。
- [repetitions.ts](../../src/presentation/repetitions.ts) 服务于单叶默认正文窗口规划器（[presentation/window.ts](../../src/presentation/window.ts) 的 `planWindow`）：对未指定 `lines`、`pages` 和 `limit` 的整篇默认正文窗口，演示文稿以 `contentLayer="notes"` 的完整连续块为单位逐行比较同一窗口内不同幻灯片的备注；PDF 使用精确页跨度、`PDF_NO_NATIVE_TEXT` 与规范页标记定位仅有页号和 `[visual-only page]` 的连续页面。首份保留，后续范围在引用更短时显示原行号与对应位置；折叠的演讲者备注同时给出展开该段的 `lines`。公开查询读取的序列窗口（`planViewWindow`）按原始行交付，不设置 `repetitions`。
- `docio-text.lines` 保存单叶规划器的展开内容。`repetitions[]` 用 `startLine`、`endLine` 和 `originalLine` 描述重复区间及其在当前响应里的首份起点。结果校验和渲染复核范围、原文逐行相等性或成对的规范页标记。`docio-view.lines` 直接保存交付行与 `group` 索引；显式行窗、选页、搜索和大纲按对应的叶行号交付。

## 结构化阅读事实与窗口候选

文本叶（`TextResource`）除正文行外保存三类结构化事实（定义见 [resource-types.ts](../../src/resource-types.ts)）：

| 事实 | 核心字段 | 作用 |
| --- | --- | --- |
| 告警 `ResourceAlert` | `code`, `message`, `severity`, `unit`, `source`, `impact`, `count`, `lines`, `params` | 驱动窗口注记优先级与语义质量（`degraded` / `deferred-visual` / `blocking`） |
| 引用 `ResourceReference` | `uri`, `label`, `kind`, `inline`, `lines`, `scope`, `role` | 绑定正文内联标记与整叶证据导航（`scope: 'document'`） |
| 单元 `TextUnits` | `kind` (`page`/`slide`/`sheet`/`section`), `total`, `spans`, `exact` | 标识窗口所处的文档单元范围及大纲起点 |

- `resource-projection.ts` 在长行折行时同步重映射块、单元跨度和引用行号；`resource-index.ts` 在紧凑 `meta/source-map.json` 中透传合并块的 `mergedBlockIds` 与联合外包框。
- 长单元格的续行窗口同时定位表头、合并区及本格的起始行。[存储行](../../src/stored-lines.ts)按所需的各段行号分别读取。正文与表格检索按同一单元格的续行标记拼接文字。演示稿目录和大纲排除重复图片提示，数学题的节选使用完整的行内公式或等式左侧。
- `resource-window.ts` 生成 `WindowCandidate`，按内部起始行、`limit` 和 `readMaxBytes` 截取正文行，附带跨表格或工作表续读的表头上下文。`presentation/window.ts` 的单叶规划器生成带版本化叶地址、`lines` 与内部 `resume` 摘要的 `window.next`；公开查询读取把内部延续保存在检查点中，只返回 `{resume}`。单叶正文、搜索和大纲共享注记选择与动作合并逻辑。
- `readNavigation` 为 `rg` 搜索与 `outline` 投影提供冻结叶全行序列、单元跨度与标题起点；增强字面搜索做 NFKC 与大小写折叠、跨行软连接、PDF 软连字符及电子书注音双匹配，`--raw` 关闭增强，命中行保持原行号。

[diagnostic-text.ts](../../src/diagnostic-text.ts) 在问题清单中保留每个位置和代码。相同代码的逐字相同解释在引用更短时指向首份解释的行号。页码已列在位置中时，正文里的同一物理页前缀省略。已在导航区显示的诊断地址只列一次，结构化问题记录保留完整消息。

## PDF 原生文字管线

- [pdf-worker.ts](../../src/pdf-worker.ts) 使用 PDFium 读取文字与几何，沿源内容流核对 `/ActualText`、`/ToUnicode`、实际字体与编码。范围替代文字由标记内容或结构树绑定到源文字对象。普通 PDFium 文本以引擎读值进入严谨模式，异常码和可定位的编码矛盾使用对应的源位置、字体程序及绘制编码调查。符号 TrueType 字体在实际字符码缺少映射时按需检查内嵌 Unicode cmap。部分有效的映射逐码生效，未决位置在读数中以缺字符号表示，原码写入诊断和源映射。
- [pdf-native-tounicode.ts](../../src/pdf/pdf-native-tounicode.ts) 分开记录实际字符码宽度与映射表声明的编码空间。简单字体声明单一 `<0000>–<FFFF>` 编码空间且含单字节规则时，单字节目标参与逐码核对。同码重复声明、补零后目标冲突、未定义的 WinAnsi 占位槽和自定义编码保持未决。
- [pdf-native-truetype.ts](../../src/pdf/pdf-native-truetype.ts) 对显式 WinAnsi 的非符号 TrueType 字体核对源字节、映射目标、PDFium 读值和声明字宽。内嵌程序的摘要、Unicode cmap、GID、字形边界、可用的字形名和度量共同确认读值。严谨与启发式模式均接纳此类 `verified` 结果。字体未内嵌且其余证据一致时，启发式模式接纳 `supported` 结果。`TrueTypeEncoding` 按连续操作数字节保存原码、映射表、恢复依据和可用的 GID，`meta/report.json` 的 `diagnostics.fontCodeRepairs` 按字体统计位置。PDFium 折行标记与源字节 `2D` 对应时，声明单列连字符的来源。
- [pdf-native-declaration-glyphs.ts](../../src/pdf/pdf-native-declaration-glyphs.ts) 在上述码宽异常下核对连续空格。单个字符串操作数内的多个 `20` 字节对应一个空格，且完整文字对象的单字节目标、字符次序和前进方向均吻合时，两侧字符按各自原始字节偏移绑定。合并的空格保留 PDFium 读值，该绘制指令计入 `unboundTextShows`。
- [pdf-native-mark-contour.ts](../../src/pdf/pdf-native-mark-contour.ts) 核对专用 CFF 子集唯一可打印字形的实心圆轮廓。[pdf-native-emphasis.ts](../../src/pdf/pdf-native-emphasis.ts) 结合字体摘要、单字节名义字母或数字、独立绘制对象、水平基线、字号和墨迹框，把正下方的小圆点逐字绑定到唯一对应的汉字或假名。两种模式均以 `<span data-emphasis="underDot">` 表示着重范围。正文中的句点、间隔号、项目符号和数学点走普通字符路径。TrueType 字母或数字位于疑似着重位置时保留未决码。
- `EmphasisMark` 声明以空逻辑区间关联原码、字形、墨点框、正文框和原生 UTF-16 偏移。独立墨点的一次绘制对应同一标记内容范围内重复的名义字符时，原替代值保存在 `source.alternate`，`underDots.alternates` 提供声明编号、正文偏移和原值。`PDF_EMPHASIS_ALTERNATE` 在阅读窗口中提示冲突和页图。其他有效替代文字按其声明范围进入正文。相邻着重字共享样式，检索使用连续正文。
- [数学大括号](../../src/pdf/pdf-native-math-brace.ts)核对内嵌字体摘要、Identity-H 编码、GID、Unicode cmap、OpenType MATH 垂直变体、单轮廓字形和绘制尺寸。字形号直接充当字符且与文字声明相符时，左右大括号按轮廓读出，声明和原始对象路径随读值保存。[复合路径](../../src/pdf/pdfium-engine-compound.ts)按同一绘制对象的两条子路径识别成对圆括号和带三角箭头的线段。[行内括号](../../src/pdf/pdf-native-math-fences.ts)核对成对路径之间的所有字形，嵌套括号和分数按完整操作数分组，源映射保存两侧边界框。[替代文字中的符号](../../src/pdf/pdf-native-alternate-symbol.ts)按单独的符号字体槽、内嵌 cmap、绘制字形和锁定符号表核对相同的 ToUnicode 读值。
- [白色文字](../../src/pdf/pdfium-engine-contrast.ts)在未旋转、具有其他颜色的文字且无覆盖半页的单张位图时按需核对页面像素。核对使用至多 150 万像素的合成画面，白色填充的完整字形和周边均为白色时，字形参与不可见行判断。普通文字行和重组的公式行按整行判断。首次读取页首时提示隐藏内容，`hidden` 阶段（或 `hidden/` 地址）提供该页隐藏读值。默认文本、Markdown 和 HTML 导出取可见行，原生 JSON 与证据文件提供原文。
- [pdf-native-inline-order.ts](../../src/pdf/pdf-native-inline-order.ts) 依据横向基线、字号、文字对象内的字形顺序和字形间距，重排跨对象错序的中文行。下划线可出现在中西文混排标识中。全角标点墨迹较窄时以相邻字形起点的距离核对字宽，重排结果保留各段的 UTF-16 源范围。
- 默认路径读取达到 `pdfFirstPageThreshold`（默认 300 页，0 关闭）且处于 `maxDocumentPages` 范围的 PDF 时，宿主先检查页数，再按页读取并按 `documentReadBytes` 填充窗口；内部延续继续使用该分页计划，公开续读经不透明游标恢复并按页交付。显式行号与全书搜索、大纲使用全文行号。同一窗口的页面共享[输入快照](storage-and-lifecycle.md)，每个单页任务在[子进程](worker-and-parsing.md)中校验源摘要并取得独立解析状态。
- [pdf-native-structure.ts](../../src/pdf/pdf-native-structure.ts) 从已解析的 PDF 目录和物理页字典提取书签、命名目标、批注、回复、链接与表单，深度受 `maxNestingDepth` 约束、总量受 `maxArtifactBytes` 约束。密码字段显示占位符。页索引与大纲将已解析的书签绑定到物理页。单页读取也发布文档级结构，`bookmarks.txt`、`forms.txt`、`comments.txt`、`links.txt` 和 `meta/ir.json` 的 `structure` 节复用同一份记录。后三种文本字段可按页读取。结构检索使用对应叶的行号。交叉引用按对象号、偏移和代号核验，空闲链表头（对象 0）的代号仅作占位。目录解析不可用、页数不一致或达到结构预算时，字段读取和检索显示范围不完整的提示。
- [网格核验](../../src/pdf/pdf-native-ruled-geometry.ts)用互相连通的横、竖线划分表格单元格，按交点的实际描边厚度判断跨行或跨列区域。白色边线依靠各单元格的填充矩形复核。末列右侧有明确间隔的同行独立文字以 `[right]` 保留在表格外，来源映射保存单元格和旁注各自的区间。
- [批注定位](../../src/pdf/pdf-native-annotation-anchors.ts)将矩形和标注四边形转换到显示页坐标。引文采用与正文相同的逻辑字符和字体替换，要求显式选区或紧贴文字的链接矩形。标有遮盖的页面、隐藏标注和不完整结构仅提供位置与批注记录。[批注阅读](../../src/pdf/pdf-annotation-reading.ts)按页内顺序排列，回复引用可见序号，重复链接按页合并计数。整篇字段在首次访问时复用已发布的页索引，[补取任务](../../src/pdf/pdf-native-annotation-index.ts)在一个工作进程内读取其余相关页，页上下文受 `maxDocumentPages` 约束。
- [pdf-native-form-values.ts](../../src/pdf/pdf-native-form-values.ts) 根据按钮状态、控件顺序和 `Opt` 读取导出值。选择框按保存值和相符的选项索引解析显示文字，索引无法核实时采用能唯一对应的名称。`forms.txt` 优先使用字段说明和可核实的选择值，将同页同一父字段的相同读值合并为一行。`meta/ir.json` 的 `structure` 节保留各控件的对象号、坐标和字段信息。
- [office-field-readings.ts](../../src/office/office-field-readings.ts) 按 Word 批注故事和演示稿批注记录生成 `comments.txt`。Word 关系及静态 `HYPERLINK` 域和演示稿的超链接动作生成 `links.txt`。检索按字段内容匹配，保留用于定位的对象路径或幻灯片页号。
- 工作簿检索按表保留命中、行号和续读位置。隐藏表的匹配组显示可见性，完整工作表的连续空结果在文本中按表号区间合并，带范围的选择保留各自地址。
- PDF、演示文稿、电子书和工作簿的 `issues.txt` 导航与清单共用影响级别分类。存在阻断或降级项时，导航标注清单总条数，清单按影响级别分组。
- PDF 链接的 URI 字节串兼容带字节序标记的 Unicode、无标记的有效 UTF-8 与 PDFDocEncoding。PDF 目录的 `Names/EmbeddedFiles`、关联文件 `AF` 与页面 `FileAttachment` 提供附件清单。访问 `embedded/index.txt` 或 `meta/report.json` 时，[pdf-attachment-resources.ts](../../src/pdf/pdf-attachment-resources.ts) 在 `maxEmbeddedDepth` 内按需取出文件流，校验长度和摘要，复用嵌入文档挂载与命名逻辑。文件名以 `UF` 优先，原名可用且后缀符合内容格式时参与地址生成。清单为每个支持的 Office 或 PDF 子文档列出版本化 URI。
- XML、JSON、TXT、CSV、TSV 附件以 `embedded/<N>/reading.txt` 提供原文。解码采用严格 UTF-8 或带字节序标记的 UTF-16，统一换行，原始字节总量受 `maxArtifactBytes` 约束。达到嵌套深度上限时清单显示名称和限制信息。页面内位图的 `pages/<N>/figures/index.txt` 以短地址列出源像素尺寸和页内位置。[邻近标签](../../src/pdf/pdf-native-image-labels.ts)按位置排列具有单侧同行文字的小图，显示与该图相邻的文字，沿用源位图编号。`meta/pages/<N>/figures/<K>/record.json` 记录尺寸与裁剪边界。
- 在源位置连续、同字体且属于同一绘制指令的普通文本行中，4 个及以上未决码合并为包含全部十六进制码的标记，逐码证据仍在源映射和诊断中。
- 原 PDF 整篇读取在单个任务中完成全部物理页并校验后一次发布 `pdf-document-text`；并行度取可用 CPU 数、`pdfMaxWorkers`（默认 6）与总页数按 60 页分片向下取整的最小值，至少为 1。并行度大于 1 时，`pdf/pdf-native-extraction.ts` 通过 `worker_threads` 复用 `pdf-worker.js` 将连续页区间分发至并行分块并按物理页序流式拼接（输出与单线程逐字节一致）。指定 `page` 仅提取该页（可复用已缓存全文）。每页以生成的 `[page n]` 开头，与物理页图一一对应。
- PDF 图形对象中的多张位图和连续文字由 [pdfium-engine-clip.ts](../../src/pdf/pdfium-engine-clip.ts) 和 [pdf-native-visual-coverage.ts](../../src/pdf/pdf-native-visual-coverage.ts) 按同一 Form XObject 的直接成员定位。图内文字以 `[figure labels · pages/N]` 和 `[end figure labels]` 划定范围。[pdf-native-figure-labels.ts](../../src/pdf/pdf-native-figure-labels.ts) 依据基线和字形位置排列横排标签，配对分开绘制的上下标。等号、分数线、上下对齐的整数与同基线字母共同确定形如 `x = (1/3) T` 的读值。来源映射记录各标签的原始行、UTF-16 区间、边界框和分数线位置。[pdf-native-figure-validation.ts](../../src/pdf/pdf-native-figure-validation.ts) 在结果校验时按原文重建读值并核对整个图内文字范围。
- [pdf-native-line-numbers.ts](../../src/pdf/pdf-native-line-numbers.ts) 按共享基线、等宽字体、连续编号和稳定行距识别单独绘制的程序行号列。编号和内容按垂直顺序投影，空行保留其编号。可测得字符间距时按列位置补空格。来源映射以 `mergedSourceLines`、`mergedJoiners` 和分段声明范围记录合并证据，以 `bboxUnit` 记录坐标单位。
- [pdf-native-inline-graphics.ts](../../src/pdf/pdf-native-inline-graphics.ts) 根据相邻水平字形间隙中的成组填充轮廓生成 `[graphic]` 标记。启发式模式还在行首、字间及行尾检查单个轮廓、位图和软掩码墨迹，过滤重叠文字、重复图标列及横线。来源映射的 `inlineStyles` 记录插入位置和图形边界，`PDF_INLINE_GRAPHICS` 提供页图定位。
- [PDF 行投影](../../src/pdf/pdf-native-line-text.ts)以 `[continued]` 标明同一阅读行内的续读，表格长行优先在格间和词间断开。首段源映射保存对应的单元格、行列跨度和文字范围。检索拼接续段时沿用原有空白。整行红字的行首为 `[red]`，局部红字按字形范围标记。
- 版面投影按需处理：横排中文错序字形重排、单列倒序/编号列表/评分栏流序、依据水平基线及相邻正文几何位置归位的独立题号与同行填空栏（`pdf/pdf-native-flow-order.ts`）、独立描边分栏小片（`pdf/pdf-native-panels.ts`）、填充线条和描边网格表格（`pdf/pdf-native-ruled-table.ts`）、未声明折行软连字符哨兵 `U+FFFE`（`isHyphen`）还原为 `-` 并记录 `wrapHyphenOffsets` / `softHyphens`（保留 `raw.json` 原始 `nativeText` 并由 `pdf/pdf-declaration-validation.ts` 逐字核验）、保留作者给出的 CJK 兼容汉字及康熙部首、行内样式与软连字符（`pdf/pdf-native-inline-styles.ts`）以及图像覆盖率/OCR 层提示（`pdf/pdf-native-visual-coverage.ts`）。原 PDF 与 Word 布局 PDF 共用此提取器。

- [TrueType 符号](../../src/pdf/pdf-native-truetype-marks.ts)在使用单一 Macintosh 字节映射的内嵌符号子集上核对字体程序摘要、字符码、字宽和显示边界。[轮廓识别](../../src/pdf/pdf-native-truetype-contour.ts)解析单一路径的边和二次曲线，根据形状、字体用途和相对字身尺寸区分方块、圆点、数学中点和右单引号。`TrueTypeMark` 记录保存字形索引、轮廓范围、替换区间和相应的源声明值。
- `pdf/pdf-native-cff.ts` 解析 Type 1C 和 OpenType 的 CFF 1 名称型字体。简单字体的字符码按 PDF Differences、显式基础编码和内嵌编码的相应优先次序绑定。字形证据包括源操作数、流引用、程序 SHA-256、GID、字形名和编码来源。`glyphReadings` 保存实际使用位置的编码问题。ToUnicode 与绘制编码发生具体分歧时，正文保留声明文本，通过 `data-pdf-encoding="unverified"` 标示该位置，源映射同时记录绘制编码读值。无法核实的字形显示为 `[unknown symbol]`，折行以整个标记为单位。相同字体和绘制指令中的连续缺字可合并为计数，字体字符码及位置仍由 `glyphReadings` 逐个保存。矢量图和内嵌图形标记提供页内位置或数量。
- 替代文字中的私用区标量按原声明保留。其他私用区位置由 `pdf/pdf-native-pua.ts` 结合绑定的字体、适用的符号表和恢复模式生成读值和证据。根据 CID/GID 反查的名义等价需要源私用区标量与绘制编码指向同一 GID，并核查竞争映射。已匹配的编码和字形表确认缺字时记录 `embedded-font-notdef`。程序或来源不可核实时记录 `unverified-embedded-font-glyph`。未决的私用区位置显示原码位。启发式读值直接进入正文、搜索和文本导出，决策记录保存在源映射中。
- 线框表格保留单元格在源行中的 UTF-16 范围，按范围应用字符恢复。表格行的 `source-table-cells` 证据将读值或未决位置绑定到相应单元格，宿主使用同一源范围重放单元格文字。
- `pdf/pdf-native-script-geometry.ts` 以相邻正文字的字号、水平基线和墨迹边界判定前置或后置角标。`pdf/pdf-native-split-script.ts` 以相接字框、共享正文基线及横线位置判定跨物理行的角标。合并映射记录 `mergedSourceLines`、`mergedJoiners` 和 `rejoin-split-script-line`。连续声明以完整的 `declarationRange` 记录，有间隔的声明按原行列入 `sourceLineDeclarationRanges`。物理行和源文本保存在 `raw.json`。粗体数值证据取自 100 至 1000 范围内的字重，显式粗体字体名也参与判定。
- [图形关系](../../src/pdf/pdf-native-shape-graph.ts)从完整矩形、圆角框、椭圆和筒形框中的标签以及唯一接触的端点生成连接行、分支层级与定向步骤。共同外框和右侧文字分别标识。[文本树](../../src/pdf/pdf-native-text-tree.ts)按线段两端的独立文字和父子层次排序，[数组](../../src/pdf/pdf-native-array-lines.ts)保留每行方格的分段和中间说明。[带旁注的层级图](../../src/pdf/pdf-native-levels.ts)核对各层虚线、分支箭头和右侧标签，用 `·` 分隔同一父节点下的项，`│` 分隔不同父节点下的项，`┄` 引出该层右侧的文字。横向分隔线上方的独立标题排在正文之前，和物理页号一致的孤立小号角标合入页标。
- [分栏阅读](../../src/pdf/pdf-native-column-diagrams.ts)按单条长竖线或连续的一列等距短线分开含矢量图的左右栏。跨栏的原生行依字形间隔拆分。[标签分组](../../src/pdf/pdf-native-label-bands.ts)按图形位置、垂直间距和基线排列短标签，密集标签按区域列出并合并重复读值，横纵位置一致的连续数据行以 `[aligned]` 起始。与插图并排的多行说明按共同边界归在一起。校验器按来源区间复原展示行并检查覆盖和重复计数。单独的图形数量提示统计尚未定位的区域。
- PDFium 的可见路径按页面和嵌套 Form 的变换矩阵投到同一坐标系。实心或描边箭杆与箭头几何匹配后移出行内横线候选。图元依空间网格聚类，结合箭杆、短标签、斜曲线和复杂轮廓判定图形区域。`raw.json` 的 `vectorDiagramClusters` 记录区域范围，正文给出物理页图入口。达到空间分析预算时附上 `PDF_VECTOR_GEOMETRY_INCOMPLETE`。

- 启发式模式下，独立的底角页码归入 `page-margin`。水平文字具备完整几何且常规流、表单和面板规则未接管时，[pdf-native-flow-order.ts](../../src/pdf/pdf-native-flow-order.ts) 检查顶部标题带和贯穿两栏正文的唯一空隙。左右栏各至少三行，按栏内纵坐标输出，审计记录 `two-column-gutter-flow` 与 `gutter` 边界。红字按行内样式渲染。
- PDF 未决私用字符在行映射的 `unmappedPuaMarkers` 中保存可用的竞争候选。文档问题清单列出有界样例。

## 常见资源路由模式

| 路由 | 含义 |
| --- | --- |
| `reading.txt`、`index.txt`、`issues.txt`、`versions`、`versions/<N>` | 主正文、三段式导航、问题账本、版本列表与版本根 |
| `comments.txt`、`links.txt`、`forms.txt`、`bookmarks.txt`、`embedded/index.txt`、`media/index.txt` | 批注、超链接、表单、书签、嵌入清单与音视频清单，按格式及提取内容发布 |
| `pages/<N>/`、`slides/<N>/`、`sheets/<N或表名>/`、`sections/<N>/` | 物理页、幻灯片、工作表与电子书章节。幻灯片备注位于 `slides/<N>/notes.txt` |
| `tables/<K>`、`figures/<K>`、`equations/<K>`、`drawings/<K>` | 正文表格、图片、Word 公式和结构化绘图。Word 绘图的 `read` 提供关系、图表或形状记录，`read_image` 在同一地址选取可用的独立绘图或 DOC 示意图。可定位的 PPTX 表格共用短地址，`read` 返回单元格，`read_image` 返回声明边框内的幻灯片局部。页、幻灯片、工作表与 Word 故事内的对象以单元路径为前缀 |
| `meta/report.json`、`meta/source-map.json`、`meta/ir.json` | 报告、逐行映射和结构数据。页、幻灯片、工作表及范围的单元路径位于 `meta/` 与文件名之间 |
| `meta/…/record.json`、`meta/…/table.html`、`meta/objects/…/source.xml`、`meta/objects/…/payload.bin` | 对象记录、表格 HTML、Word 源片段与嵌入字节 |

[object-coverage.ts](../../src/office/object-coverage.ts) 汇总选中幻灯片形状树、Word 故事及工作簿已展开单元。幻灯片实例以容器顺序区分，保留父组、变换后的范围、视口相交状态和关系 ID。关系表区分内部引用、外部目标、无引用、缺关系和缺部件。Word 包的部件处置与兼容分支统计来自已有清单。工作簿的总表数取自绑定目录，绘图的源顺序、锚点、隐藏数及选区外实例数保留在工作表 IR 中。

[header.ts](../../src/presentation/header.ts) 和 [view-address.ts](../../src/presentation/view-address.ts) 共用 `Base` 定位行。版本根相对路径由 [resource-uri.ts](../../src/resource-uri.ts) 按工具核对实际叶。多资源的 `Source` 切换正文坐标，命中与续读保持各自叶的行号。普通完整结果以宿主包络结束，有后续窗口时保留完整 `Next` 对象。工作簿查询把扫描范围与遗漏合在同一条提示里。单页的已覆盖备注、已交付的图像动作及同一条导航按窗口和会话过滤。

坐标表的语法说明按已投影单元格所在行和会话实际收到的提示去重。表格标记、图表前言和未命中的查询不消耗首次说明。表内跳读所需栏目在内联阅读和独立表格间共用相对行区间。列名和跨行合并的分组栏目作为带原行号的上下文，图表在预算内附加轴与系列的来源说明。相邻续读复用当前上下文中已交付的栏目。

`index.txt` 依次列出 `[Summary]`、`[Units]` 与 `[Sub-resources]`。PDF 与演示稿的索引、大纲在单元内优先取标题，缺少标题时取首条可读正文，正文候选中完整文字的优先级高于孤立字符。纯图页的大纲在可用 `read_image` 时提供 `read_image(query="… | pages N")`，否则显示 `[visual-only page]`。`issues.txt` 的 `[Actionable Gaps]` 按影响和问题代码分组，列出位置、查看参数与代表性说明，`[Summary]` 汇总计数，`[Machine Evidence]` 指向报告及源映射。`Explore` 最多显示四项，包含已列出的账本时省略重复诊断入口。Word 使用段落源文字生成标题，对象标记折叠为数量。电子书按目录目标标注章节内行号，未由目录覆盖的章节附在后面。

[resource-report.ts](../../src/resource-report.ts) 生成文档报告，含 `source`、`coverage` 与 `issues`，并按来源附加 `provenance`、`diagnostics`、`compatibility`、`workbook`、`layout` 或 `embedded`。重算基线 `recalculated/` 位于 `meta/` 之前。
