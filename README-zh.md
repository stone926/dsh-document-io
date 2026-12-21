# dsh-document-io

[English](README.md) | 中文

面向 DeepSeek Harness（DSH）的文档读写插件，通过共享同一套资源查询语法的 `read`、`read_image` 与 `export` 工具，为模型与工作流提供 PDF、Office 文档及电子书的结构化阅读、页面/选区图像渲染、检索、大纲导航以及便携文件导出能力。

查询从路径、Glob、花括号枚举或精确 `docio://` URI 开始，以 `|` 逐级应用阶段；`;` 按书写顺序汇集分支，括号限定作用域。普通 UTF-8 文件和文档共用这一查询入口与按来源分组的 `docio-view` 窗口。普通文件由 DSH 文件系统解码，读取会更新宿主的编辑版本记录。普通图片和文档页图、插图、工作表区域图由 `read_image` 交付。

- **当前版本**：`0.14.0`（适配 DSH `0.3.0-rc.3`、Node `>=22.19.0`、PDFium `@embedpdf/engine-runtime` `3.4.0`）。参见 [宿主注册兼容性](docs/known-limitations.md)。
- **轻量边界**：宿主依赖均通过 `peerDependencies` 声明，不包含用户配置、凭据、模型权重或第二套 DSH 运行时。

## 支持格式与能力

| 格式 | 原生文本、检索与大纲（`read`） | 图像渲染（`read_image`） | 便携导出（`export`） | 运行后端 |
| --- | --- | --- | --- | --- |
| **PDF** | 整篇或 `pages` 选页原生文字、`outline` 大纲、版面/分栏/线条表格投影、PUA 与字体编码恢复 | 单页、多页（`pages`）或整篇光栅化，支持按次 `dpi`（24–600） | `text`、`markdown`、`html`、`json`、`png`、`pdf`（`pages` 选页复制）、`original` | 内置 Node PDFium |
| **DOCX** | 基于源位置的 WordGraph、表格、页眉/脚注/批注、OMML / EQ / MTEF / AxMath 公式、内嵌图片、`outline` 大纲 | 内嵌图片（`docio://…/image.png`）、单页/多页或整篇 Office 布局页（`pages`、`dpi`） | `text`、`markdown`、`html`、`json`、`csv`/`tsv`（表格）、`png`、`original`、`xml`、`pdf`、`docx`、`odt` | 内置 Node worker（布局与转换需可选 `officeKit`） |
| **DOC** | 经 `officeKit` 归一化并带原始字段书签恢复；无 `officeKit` 时支持静态二进制正文兜底 | 内嵌/缓存图片与单页/多页 Office 布局页 | 同 DOCX | Node worker + 可选 `officeKit` |
| **PPTX** | 整份或指定多页文本、表格、图表、SmartArt、讲者备注、嵌入 Office 文档与 OLE 数学公式、`outline` 大纲 | 单页、多页或整份源幻灯片图（`pages`、`dpi`，含隐藏页）与内嵌图 | `text`、`markdown`、`html`、`json`、`csv`/`tsv`（表格）、`png`、`original`、`pdf`、`pptx`、`odp` | 内置 Node worker（幻灯片渲染与转换需可选 `officeKit`） |
| **PPT** | 校验旧式容器并经 `officeKit` 归一化，结合原始二进制文本/OLE 证据交叉核验 | 源幻灯片图（`pages`、`dpi`）与内嵌图 | 同 PPTX | Node worker + `officeKit` |
| **XLSX** | 稀疏单元格记录、公式表达式与保存缓存、合并区域、批注、绘图、隐藏表、按需重算（`recalc` 阶段或 `recalculated/` 路由）、`outline` 大纲 | `range` 选区、整表已用区或 `range *`、全部可见表（省略选择器）与打印页（`pages`、`dpi`） | `text`、`markdown`、`html`、`json`、`csv`、`tsv`、`png`、`original`、`pdf`、`xlsx`、`ods`（支持 `recalc`） | 内置 Node worker（区域图、转换与重算需可选 `officeKit`） |
| **XLS** | 校验旧式容器并经 `officeKit` 归一化 | 工作表区域图与打印页 | 同 XLSX | Node worker + `officeKit` |
| **EPUB / AZW3 / MOBI** | 章节正文、元数据、注音（Ruby）、CSS/样式证据、嵌套表格、批注、内嵌图、`outline` 大纲 | 内嵌图片（`docio://…/image.png`） | `text`、`markdown`、`html`（离线）、`json`、`csv`/`tsv`（表格）、`png`（图片叶）、`original` | 内置 Node worker（不含 DRM） |

> Sharp 仅在需要探测、裁剪或转码图像时按需加载。未安装 Sharp 原生库时，文档文字读取（含基于 PDFium 的 PDF 原生文字）仍可正常工作。

## 核心功能

- **统一查询语法**：`read`、`read_image` 与 `export` 共用 `query`。路径、Glob、`{a,b}`、`docio://` URI 之后按顺序接 `recalc`、`visible`（默认）/`hidden`/`all`、`outline`、`pages`、`range`、`lines`、`rg` 阶段。`;` 汇集有序分支，`|` 右侧的分组对每个输入分别展开；例如 `a.docx | outline; b.docx | all` 得到两份独立呈现，`a.docx b.docx | (outline; all)` 为每份文件各生成大纲与全文。
- **检索、大纲与上下文**：`rg` 默认是区分大小写的 RE2 正则；`-F` 字面、`-i` 忽略大小写、`-Fi` 同时设置两者，`--raw` 关闭 NFKC 与排版连接增强。`-A N`/`-B N`/`-C N` 扩展前后文，`--field value|formula|comment|link` 限定工作簿字段或文档的批注、链接。`outline | rg` 在投影后的大纲条目上检索，`-A`/`-B`/`-C` 按相邻的所选条目扩展。
- **稳定 `docio://` 寻址与版本历史**：
  - 文档以可读文件名别名挂载（如 `docio://report.pdf/reading.txt`、`docio://slides.pptx/slides/2/figures/1/image.png`、`docio://budget.xlsx/sheets/1/ranges/A1-D20/reading.txt`）。
  - 源文件字节变化后自动递增整数版本号，在下次读取时输出一次性变更提示，并通过 `docio://<alias>/versions` 与 `docio://<alias>/versions/N/…` 保留历史版本可读性。
- **有序分组视图与可续读窗口**：公开 `read` 始终返回 `docio-view`：每组保留来源、阶段、行号、模式与搜索条件，`lines` 用 `group` 索引组。`window.next` 是 `{resume}` 或 `null`，`Next:` 给出完整续读对象。续读游标是不透明、可重放的短串，绑定工作区、会话、规范查询、冻结来源身份与版本，使用容量 256、空闲 30 分钟的进程内存储。
- **可核验的来源保真与证据**：保留源坐标、公式与保存缓存、字体/符号映射与结构化诊断（`diagnostics.txt`、`issues.txt`、`source-map.json`、`data.json`），并阻止普通文本编辑工具误改或误删二进制文档。
- **单文件、目录与批次 `export`**：通过 `query` + `format` 选择导出内容。一个精确来源的单个任务沿用单文件或目录推断，例如 `output="report.pdf"` 或 `output="spec.md/"`；Glob、花括号、多路径、多分支、多区域 `range` 与 `range *` 固定写入新批次目录，每件位于 `0001-report/` 这样的子目录，根 `manifest.json` 记录来源、版本、呈现、选区、文件与状态。主产物、纯媒体 `assets` 与按需 `evidence` 物理分离；`outline` 可导出 text、markdown、html、json 的完整大纲。
- **DSH UI 全量可视化配置**：所有容量预算、深度限制、图像参数、工作簿/表格选项、Worker 线程与堆内存、缓存及超时参数均完整声明在插件 `Config` schema 中，用户可直接在 DSH 界面查看并修改。

## 安装与配置

从干净的源码检出构建并验证发布包，再安装到目标 DSH profile：

```powershell
npm run release -- pack
npm run test:install -- <tarball>
dsh plugin --profile <profile-name> add <tarball>
```

如需旧式 Office 归一化（`.doc`/`.xls`/`.ppt`）、Word/工作簿布局 PDF、幻灯片/工作表区域图或 XLSX 公式重算，请在对应 profile 中同时启用宿主共享服务 `office-kit`。

启用插件后，在 Desktop 或 Web 端打开 **插件 → 已安装 → dsh-document-io**，点击右上角的 **配置**。也可在下方的 **包含的组件** 中点击 **dsh-document-io ›** 进入独立配置页。

- 常用页包含阅读恢复、默认分辨率、工作表区域截图和读取窗口。文档处理和高级设置按用途分组，搜索框可跨分类查找中文名称、英文名称或配置键。
- 各分类共用一份草稿。点击 **保存** 后，新请求使用更新后的配置。离开页面会丢弃未保存的修改。
- **已自定义** 汇总显式覆盖和草稿。恢复默认会移除对应覆盖，回到继承值或插件默认值。确认全部恢复后仍需保存。
- 界面可切换容量和时间单位。配置补丁使用整数字节和毫秒，名称以 `Mb` 结尾的内存项使用 MiB。

也可以在 profile 配置补丁中指定设置。

```yaml
- id: document-io
  config:
    recoveryMode: strict           # heuristic 还可恢复字符、PDF 版面和幻灯片连线，跨文本框搜索并补充目录摘录
    maxInputBytes: 268435456       # 单文件输入上限（默认 256 MiB）
    maxDocumentPages: 2000         # 整篇读取/多页导出页数上限
    maxNestingDepth: 256           # XML/HTML/CSS/图表/PDF 结构最大嵌套深度
    maxEmbeddedDepth: 4            # 嵌入 Office 文档递归提取深度（0 为禁用）
    renderDpi: 144                 # 渲染分辨率（24–2400 DPI）
    workerMemoryLimitMb: 0         # Worker V8 堆内存 MiB（0 表示按产物预算自动推导）
```

工作区数据隔离存放在当前会话工作区的 `.agents/docio/` 下：`cache/` 存放临时作业与 LRU 缓存，`resources/` 存放已登记别名、版本快照与冻结资源叶，`export/` 存放默认导出目录包。续读游标只保存在插件进程内存中，不写入工作区。

## 使用示例

三个工具都从 `query` 开始，例如 `read(query="report.pdf")`。默认读取（`visible`）只输出可见正文；文档存在隐藏内容（如 PPT 隐藏幻灯片/形状、Excel 隐藏表/行列/筛选行、Word 隐藏文字/绘图/修订、PDF 非扫描页不可见文字/关闭 OCG 图层/隐藏表单、电子书静态隐藏块/非线性章节）时，首屏会给出紧凑摘要，可追加 `hidden` 或 `all` 阶段（如 `report.pdf | all | rg risk`），也可直接读取 `docio://<alias>/hidden` 或 `all` 地址。遇到含图形的页面时，响应会按需提示使用 `read_image` 和对应页码。

`pages` 与 `lines` 都从 1 开始计数，区间包含两端：`pages -8` 选中前 8 项，`lines 40-` 从第 40 项到末尾，`1,4-6,10-` 合并多段。`read`、`read_image` 与按页导出都用 `pages 1-` 选择全部页或幻灯片，受各自的数量和容量上限约束。`lines 1-` 使用整篇文档的连续行号。每个选中页、工作表或矩形拥有自己的行号，`limit` 对整个响应生效。Word 指定页使用 Office 布局文本层。分组结果中的相对 `Source` 路径拼接到开头的 `base`，单独的根正文可以直接用 `root` 回读。续读时，将 `Next:` 后的 JSON 对象（形如 `{"resume":"…"}`）直接作为 `read` 的参数；省略 `limit` 时继承上一窗口的设置；续读时显式传入只改变本次交付大小（不改变起点），并成为后续省略 `limit` 窗口继承的设置。同一游标可重复调用并返回相同位置；前进会得到新游标。若来源版本已变化，续读会要求重新执行原查询。普通文本每次读取当前文件；若编辑导致行号变化，可重新查询。默认读取达到 300 页的 PDF 时，首个窗口按页切分，使用页内行号和版本化地址；门槛与窗口大小可在配置中调整。

程序读取的文本结果始终是 `docio-view`。它包含 `path`（路径摘要）、`query`（规范查询）、`mode`、所有组一致时的 `find`、`groups`、带 `group` 索引的 `lines`、`notes`、`hints` 与 `window`。每行有组内局部行号 `number`、`text` 和 `role`（`body`、`hit`、`context`、`outline`）；`line.group` 指向 `groups`。每组记录 `file_path`、`totalLines`、`hints`、`mode`、`find`、`outline`、`source`、`query`（仅阶段描述）以及失败时的 `error`；多来源结果的顶层 `source` 省略，`path` 用 `; ` 连接来源摘要。`window.stop` 为 `end`、`window`、`limit` 或 `cap`，`window.next` 为 `{"resume":"…"}` 或 `null`。将非空 `window.next` 原样传给 `tools.read` 即可续读，显式 `limit` 会保留。原生 `read_image` 逐张交付；程序中的多图选区返回一张带标签的总览（`panels` 保存各原图地址），查看细节可单独选页或缩小区域。

`rg` 默认区分大小写，使用 RE2JS 左端最长匹配。`-F` 切换为字面查找，`-i` 忽略大小写，`-Fi`（或 `-iF`）规范化为 `-Fi`；`--raw` 关闭 NFKC 归一化、排版控制清理、软换行连接和阅读变体匹配。正则可在同一连续选区的最多 16 行中匹配换行，文档按可连接的正文块划界。`-A N`/`-B N` 取一侧前后文，`-C N` 取对称前后文，`N` 为 0 至 `readLimit`，`-C` 不能与单侧标志组合。`--field` 限定 `value`、`formula`、`comment`、`link`；默认覆盖全部可搜字段。PDF、Word 和演示文稿的 `comment` 与 `link` 搜索定位到 `comments.txt` 和 `links.txt`。`outline` 与 `--field` 互斥。

`range` 阶段接受表名、带表名的 A1 地址、整行、整列及以空白分隔的多个区域；`"'Q 1'!B:F"` 表示 Q 1 表的 B 至 F 列。名为 A1 的表写作 `"'A1'"`。整张表的 URI 或仅有一张可见工作表的工作簿可省略表名。`range *` 单独使用，枚举全部普通工作表（含隐藏表，跳过图表页）；`read` 与 `read_image` 按表分别输出，`export` 把每个区域或表拆成独立任务。`read_image` 与 `export` 的 `range` 同样使用这一语法。PDF 与 Word 还提供 `bookmarks.txt`、`forms.txt`，PDF 结构位于 `meta/ir.json`。

`read_image` 接受 `query` 与可选 `dpi`（24–600）。同一查询可以合并多个来源或选区，结果按查询顺序交付；多来源时 `sources` 列出全部来源，`source` 为其中第一个，程序总览的 `panels` 记录各张原图地址与标签。一次调用中的普通图片必须是唯一的来源：多个普通图片之间、普通图片与文档渲染之间的混排都会被拒绝。任何分支渲染失败、越界、未匹配的 Glob 或超限都会整批拒绝，不保存部分附件。`read_image` 不接受内容层、`recalc`、`outline`、`lines` 或 `rg` 阶段；含文字层的 URI（如 `pages/1/reading.txt`）映射到同版本的兄弟 `image.png`，`hidden/`、`all/` 等内容层地址不能渲染为图像。Excel 的 `pages` 是打印页，`range` 是工作表区域，省略选择器时渲染可见工作表的已用区域，`range *` 逐表交付。

`export` 以 `query` 与 `format` 选择导出内容。一个精确来源的单个任务沿用 `output` 的单文件或目录推断：`output="report.pdf"` 为单文件，`output="pages"` 或 `output="spec.md/"` 为目录，省略时托管在 `.agents/docio/export/` 下。Glob、花括号、多路径、多分支、多区域 `range` 或 `range *` 使用新的批次目录（即使只匹配或只产生一个任务）；每件位于 `0001-<stem>/` 等子目录，根 `manifest.json` 记录规范查询、任务来源、版本、呈现、选区、主文件与相对文件清单，回执的 `delivery` 为 `batch`。批次中 `assets` 与 `evidence` 只接受布尔值并留在各自条目目录内；单个任务沿用文件/目录路径形式。`outline` 导出完整大纲，不输出窗口截断或导航提示，格式限于 `text`、`markdown`、`html`、`json`，且不能启用 `assets`。`recalc` 对工作簿重算，`hidden`/`all` 选择内容层，`pages` 对 PDF 复制所选物理页或驱动演示稿提取与 PNG 渲染。`original` 保存包内原件或媒体字节，`xml` 导出 Word 对象 XML。`format="png"` 的 `dpi`（24–600）不要求当前对话模型具备图像输入能力。

PDF 附件清单位于 `embedded/index.txt`。清单中的 URI 可直接读取内嵌 Office 文档、PDF 或 Unicode 文本附件。第 3 页的独立图片列在 `pages/3/figures/index.txt`，图片 URI 可交给 `read_image`。独立 PNG 使用源像素尺寸，整页图包含页面裁剪、遮罩与叠加内容。

将图表旁的数据 URI 交给 `export` 并指定 `format="csv"` 或 `format="tsv"`，可导出系列标签和数据，空数据点保留为空字段。

内嵌音视频通过 `media/1.mp3`（DOCX）或 `slides/3/media/1.mp4`（PPTX）等地址访问，整篇清单为 `media/index.txt`。同一部件的多次引用在整篇清单中合并。将所列 URI 交给 `export` 并指定 `format="original"`，可保存包内原件。

```text
# 普通文本、按页筛选、行窗口与检索
read(query="src/index.ts | lines 1-8,25,40-")
read(query="notes.md | lines 1-60 | rg -Fi -C 2 'C++'")
read(query="report.pdf | pages 2,5-7 | rg -i -C 2 'revenue|profit'")
read(query="notes.docx | pages 2- | lines -8")
read(query="budget.xlsx | range January!B2:F18 February!B:F | rg --field formula '^=SUM'")
read(query="budget.xlsx | range *")
read(query="report.pdf | rg --raw 'Q[1-4]'")
read(query="contract.docx | rg -Fi --field comment 'indemnity'")

# 大纲与大纲检索
read(query="notes.docx | outline")
read(query="report.pdf | outline | rg -i risk")

# 路径展开、有序分支与共享阶段
read(query="reports/{q1,q2,q3}.pdf | pages 1-3")
read(query="reports/*.docx | outline")
read(query="a.docx | outline; b.docx | all")
read(query="a.docx b.docx | hidden")
read(query="(a.pdf | pages 1-3; b.pdf | pages 5) | rg -Fi risk")

# 读取整篇或指定页，并使用 Next 的 resume 继续
read(query="report.pdf", limit=200)
read(query="report.pdf | pages 1-", limit=80)
read(query="notes.docx")
read(query="book.epub", limit=120)
read(resume="<resume token from the previous Next>")

# 使用版本化地址与选区
read(query="docio://report.pdf/versions")
read(query="docio://budget.xlsx/sheets/1/ranges/A1-D20/reading.txt")
read(query="budget.xlsx | range Summary!B3:F30", limit=100)

# 查看单页、多页、整篇、内嵌图、工作表区域图与多来源图像批次
read_image(query="report.pdf | pages 1-3", dpi=144)
read_image(query="slides.pptx")
read_image(query="docio://slides.pptx/versions/1/slides/2/figures/1")
read_image(query="budget.xlsx | range Summary")
read_image(query="budget.xlsx | range Summary!B3:F30")
read_image(query="report.pdf | pages 1; slides.pptx | pages 2")

# 导出单文件、目录、批次、转换文件、选页 PDF、重算工作簿与完整大纲
export(query="notes.docx", format="pdf", output="deliverables/notes.pdf")
export(query="notes.docx", format="markdown", output="docs/notes.md", assets="docs/notes-assets")
export(query="report.pdf | pages 2,5-7", format="pdf", output="outputs/excerpt.pdf")
export(query="report.pdf | pages 1,3-5", format="png", dpi=144, output="outputs/pages")
export(query="budget.xlsx | recalc", format="xlsx", output="outputs/budget-recalc.xlsx")
export(query="budget.xlsx | range Summary!A1:F30", format="csv", output="outputs/summary.csv")
export(query="budget.xlsx | recalc | range Sheet1!A1:B1 Sheet2!A1", format="csv", output="outputs/cells/")
export(query="budget.xlsx | all | range *", format="csv", output="outputs/sheets/")
export(query="notes.docx | outline; report.pdf | outline", format="markdown", output="outputs/outline")
export(query="reports/{q1,q2}.docx | all", format="markdown", output="outputs/reports/")
export(query="book.epub", format="html", output="outputs/book-html", evidence=true)
```

## 开发与验证

运行完整本地验证（类型检查、生产构建检查、单元测试与打包安装验收）：

```powershell
npm ci --ignore-scripts
npm run check
```

## 文档导航

- [架构导航](docs/architecture.md) — 当前实现总览与模块事实索引
- [设计原则与决策](docs/design.md) — 产品设计、代码架构取舍与专题说明
- [模块参考文档](docs/modules/host-contracts.md) — 位于 `docs/modules/` 的详细事实手册
- [宿主注册兼容性](docs/known-limitations.md) — DSH 宿主工具注册适配边界
