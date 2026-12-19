# dsh-document-io

[English](README.md) | 中文

面向 DeepSeek Harness（DSH）的文档读写插件，通过 `read`、`read_image` 与 `export` 工具，为模型与工作流提供 PDF、Office 文档及电子书的结构化阅读、页面/选区图像渲染、搜索与大纲导航以及便携文件导出能力。

普通 UTF-8 文件和文档通过同一套 `read` 文本视图和窗口交付。普通文件由 DSH 文件系统解码，读取会更新宿主的编辑版本记录。普通图片与文档页图、插图、工作表区域图统一由 `read_image` 处理。

- **当前版本**：`0.14.0`（适配 DSH `0.3.0-rc.3`、Node `>=22.19.0`、PDFium `@embedpdf/engine-runtime` `3.4.0`）。参见 [宿主注册兼容性](docs/known-limitations.md)。
- **轻量边界**：宿主依赖均通过 `peerDependencies` 声明，不包含用户配置、凭据、模型权重或第二套 DSH 运行时。

## 支持格式与能力

| 格式 | 原生文本 / 搜索与大纲（`read`） | 图像渲染（`read_image`） | 便携导出（`export`） | 运行后端 |
| --- | --- | --- | --- | --- |
| **PDF** | 整篇或指定多页原生文字、版面/分栏/线条表格投影、PUA 与字体编码恢复 | 单页、多页（`pages`）或整篇光栅化，支持按次 `dpi`（24–600） | `text`、`markdown`、`html`、`json`、`png`、`pdf`（选页）、`original` | 内置 Node PDFium |
| **DOCX** | 基于源位置的 WordGraph、表格、页眉/脚注/批注、OMML / EQ / MTEF / AxMath 公式、内嵌图片 | 内嵌图片（`docio://…/image.png`）、单页/多页或整篇 Office 布局页（`pages`、`dpi`） | `text`、`markdown`、`html`、`json`、`csv`/`tsv`（表格）、`png`、`original`、`xml`、`pdf`、`docx`、`odt` | 内置 Node worker（布局与转换需可选 `officeKit`） |
| **DOC** | 经 `officeKit` 归一化并带原始字段书签恢复；无 `officeKit` 时支持静态二进制正文兜底 | 内嵌/缓存图片与单页/多页 Office 布局页 | 同 DOCX | Node worker + 可选 `officeKit` |
| **PPTX** | 整份或指定多页文本、表格、图表、SmartArt、讲者备注、嵌入 Office 文档与 OLE 数学公式 | 单页、多页或整份源幻灯片图（`pages`、`dpi`，含隐藏页）与内嵌图 | `text`、`markdown`、`html`、`json`、`csv`/`tsv`（表格）、`png`、`original`、`pdf`、`pptx`、`odp` | 内置 Node worker（幻灯片渲染与转换需可选 `officeKit`） |
| **PPT** | 校验旧式容器并经 `officeKit` 归一化，结合原始二进制文本/OLE 证据交叉核验 | 源幻灯片图（`pages`、`dpi`）与内嵌图 | 同 PPTX | Node worker + `officeKit` |
| **XLSX** | 稀疏单元格记录、公式表达式与保存缓存、合并区域、批注、绘图、隐藏表、按需重算（`recalculated/`） | A1 选区、整表已用区或 `*`（`range`）、全部可见表（省略选择器）与打印页（`pages`、`dpi`） | `text`、`markdown`、`html`、`json`、`csv`、`tsv`、`png`、`original`、`pdf`、`xlsx`、`ods`（支持 `recalculate=true`） | 内置 Node worker（区域图、转换与重算需可选 `officeKit`） |
| **XLS** | 校验旧式容器并经 `officeKit` 归一化 | 工作表区域图与打印页 | 同 XLSX | Node worker + `officeKit` |
| **EPUB / AZW3 / MOBI** | 章节正文、元数据、注音（Ruby）、CSS/样式证据、嵌套表格、批注、内嵌图 | 内嵌图片（`docio://…/image.png`） | `text`、`markdown`、`html`（离线）、`json`、`csv`/`tsv`（表格）、`png`（图片叶）、`original` | 内置 Node worker（不含 DRM） |

> Sharp 仅在需要探测、裁剪或转码图像时按需加载。未安装 Sharp 原生库时，文档文字读取（含基于 PDFium 的 PDF 原生文字）仍可正常工作。

## 核心功能

- **统一 `read` 工具**支持 `lines` 选行、`find` 字面或 RE2 正则搜索、`context` 前后文以及 `view="outline"` 大纲。
- **稳定 `docio://` 寻址与版本历史**：
  - 文档以可读文件名别名挂载（如 `docio://report.pdf/reading.txt`、`docio://slides.pptx/slides/2/figures/1/image.png`、`docio://budget.xlsx/sheets/1/ranges/A1-D20/reading.txt`）。
  - 源文件字节变化后自动递增整数版本号，在下次读取时输出一次性变更提示，并通过 `docio://<alias>/versions` 与 `docio://<alias>/versions/N/…` 保留历史版本可读性。
- **可核验的来源保真与证据**：保留源坐标、公式与保存缓存、字体/符号映射与结构化诊断（`diagnostics.txt`、`issues.txt`、`source-map.json`、`data.json`），并阻止普通文本编辑工具误改或误删二进制文档。
- **纯净单文件与目录 `export`**：通过单一 `output` 参数支持单文件直出（如 `output="report.pdf"`）与多文件目录输出（如 `output="slides"` 或 `output="spec.md/"`），将主产物、纯媒体 `assets` 与按需 `evidence`（含 `manifest.json`、`assets.json` 与取证 sidecar）物理分离；PNG 导出不要求当前对话模型具备图像输入能力。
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

工作区数据隔离存放在当前会话工作区的 `.agents/docio/` 下：`cache/` 存放临时作业与 LRU 缓存，`resources/` 存放已登记别名、版本快照与冻结资源叶，`export/` 存放默认导出目录包。

## 使用示例

直接传入原文件路径即可读取，例如 `read(file_path="report.pdf")`。默认读取（`content="visible"`）仅输出纯净可见正文；文档存在隐藏内容（如 PPT 隐藏幻灯片/形状、Excel 隐藏表/行列/筛选行、Word 隐藏文字/绘图/修订、PDF 非扫描页不可见文字/关闭 OCG 图层/隐藏表单、电子书静态隐藏块/非线性章节）时，首屏会输出紧凑摘要，可在 `read` 或 `export` 中传入 `content="hidden"`（或 `docio://<alias>/hidden`）及 `content="all"`（或 `docio://<alias>/all`）按需提取。遇到含图形的页面时，响应会按需提示使用 `read_image` 和对应页码。

`pages` 和 `lines` 都从 1 开始计数，区间包含两端。`-8` 选中前 8 项，`40-` 从第 40 项到末尾，`1,4-6,10-` 合并多段并按原顺序读取。`read`、`read_image` 和按页导出均用 `pages="1-"` 选择全部页或幻灯片，受各自的数量和容量上限约束。默认读取达到 300 页的 PDF 时，每个窗口最多显示两页，使用页内行号和版本化续读。门槛与窗口大小均可配置。`lines="1-"` 使用整篇文档的连续行号。每个选中页、工作表或矩形拥有自己的行号，`limit` 对整个响应生效。Word 指定页使用 Office 布局文本层。分组结果中的相对 `Source` 路径拼接到开头的 `base`，单独的根正文可以直接用 `root` 回读。续读时，将 `Next:` 后的 JSON 对象直接作为 `read` 的参数。普通文本按保存的行号续读当前文件。若编辑导致行号变化，可重新查询。

程序读取统一使用 `result.lines`、`result.notes` 和 `result.window.next`。每行有局部行号 `number`、`text` 和 `role`；存在 `line.group` 时用它从 `result.groups` 取来源（下标从 0 开始）。`line.cell` 指该行首个命中单元格。将非空 `window.next` 原样传给 `tools.read` 即可续读，显式 `limit` 会保留。原生 `read_image` 逐张交付；程序中的多图选区返回一张带标签的总览，查看细节可单独选页或缩小区域。

默认通读时，跨幻灯片逐字相同的完整演讲备注、连续纯图像 PDF 页的重复标记会保留首份，并用行号指回已展示的内容。可用 `lines="26-30"` 展开对应行，或用 `lines="1-"` 从头展开读取。搜索和显式选页使用原始行。

`find` 字符串执行忽略大小写的字面搜索。`{"regex":"…"}` 默认区分大小写，`(?i)` 切换为忽略大小写。`normalize: true` 对被搜索文本应用 NFKC 和排版还原。正则可在同一连续选区的最多 16 行中匹配换行，文档按可连接的正文块划界。`context` 接受非负整数，表示每条命中的前后对称上下文行数。

`range` 接受表名、带表名的 A1 地址、整行、整列及其数组（`export` 接受单个表名或选区字符串）。`"'Q 1'!B:F"` 表示 Q 1 表的 B 至 F 列。名为 A1 的表写作 `"'A1'"`。整张表的 URI 或仅有一张可见工作表的工作簿可省略表名。在 `read` 与 `read_image` 中，`range="*"` 选中包括隐藏表的全部工作表。工作簿 `find.field` 可限定 `value`、`formula`、`comment`、`link`。PDF、Word 和演示文稿的 `comment` 与 `link` 搜索定位到 `comments.txt` 和 `links.txt`。PDF 与 Word 还提供 `bookmarks.txt`、`forms.txt`，PDF 结构位于 `meta/ir.json`。使用 `read_image` 配合 `pages`、`range` 和 `dpi`（24–600）查看页面、插图与工作表区域图。

PDF 附件清单位于 `embedded-documents/index.txt`。清单中的 URI 可直接读取内嵌 Office 文档、PDF 或 Unicode 文本附件。第 3 页的独立图片列在 `pages/3/figures/index.txt`，图片 URI 可交给 `read_image`。独立 PNG 使用源像素尺寸，整页图包含页面裁剪、遮罩与叠加内容。

将图表旁的 `grid.txt` URI 交给 `export` 并指定 `format="csv"` 或 `format="tsv"`，可导出系列标签和数据，空数据点保留为空字段。

DOCX 和 PPTX 的内嵌音视频列在 `media/index.txt`，幻灯片还提供 `slides/3/media/index.txt` 等单页清单。同一部件的多次引用在整篇清单中合并。将所列 URI 交给 `export` 并指定 `format="original"`，可保存包内原件。

```text
# 普通文本、按页筛选及跨工作表定位
read(file_path="src/index.ts", lines="1-8,25,40-")
read(file_path="notes.md", find="C++", context=2)
read(file_path="report.pdf", pages="2,5-7", find={"regex":"收入|利润","normalize":true}, context=2)
read(file_path="notes.docx", pages="2-", lines="-8")
read(file_path="budget.xlsx", range=["一月!B2:F18","二月!B:F"], find={"regex":"^=SUM","field":"formula"})
read(file_path="budget.xlsx", range="*")

# 读取文档正文窗口与指定页
read(file_path="report.pdf", limit=200)
read(file_path="report.pdf", view="text", pages="2")
read(file_path="notes.docx")
read(file_path="book.epub", limit=120)

# 全文搜索与大纲导航
read(file_path="report.pdf", find="季度业绩", limit=20)
read(file_path="notes.docx", view="outline")

# 查看单页、多页、整篇短文档、内嵌图及工作表区域图
read_image(file_path="report.pdf", dpi=144, pages="1-3")
read_image(file_path="slides.pptx")
read_image(file_path="docio://slides.pptx/slides/2/figures/1/image.png")
read_image(file_path="budget.xlsx", range="预算")
read_image(file_path="budget.xlsx", range="预算!B3:F30")

# 读取指定工作表/选区与文档版本历史
read(file_path="budget.xlsx", range="预算!B3:F30", limit=100)
read(file_path="docio://report.pdf/versions")

# 导出单文件、多文件目录、转换后的 Office/PDF 文件及重算工作簿
export(file_path="notes.docx", format="pdf", output="deliverables/notes.pdf")
export(file_path="notes.docx", format="markdown", output="docs/notes.md", assets="docs/notes-assets")
export(file_path="report.pdf", format="pdf", pages="2,5-7", output="outputs/excerpt.pdf")
export(file_path="report.pdf", format="png", pages="1,3-5", dpi=144, output="outputs/pages")
export(file_path="budget.xlsx", format="xlsx", recalculate=true, output="outputs/budget-recalc.xlsx")
export(file_path="budget.xlsx", format="csv", range="预算!A1:F30", output="outputs/budget.csv")
export(file_path="book.epub", format="html", output="outputs/book-html", evidence=true)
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
