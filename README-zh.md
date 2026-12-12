# dsh-document-io

[English](README.md) | 中文

面向 DeepSeek Harness（DSH）的文档读写插件，通过统一的 `read` 与 `export` 工具，为模型与工作流提供 PDF、Office 文档及电子书的结构化阅读、页面/选区图像渲染、搜索与大纲导航以及便携文件导出能力。

普通 UTF-8 文件和文档通过同一套 `read` 视图和窗口交付。普通文件由 DSH 文件系统解码，读取会更新宿主的编辑版本记录。普通图片通过宿主图片工具处理。

- **当前版本**：`0.11.3`（适配 DSH `0.2.2-rc.5`、Node `>=22.19.0`、PDFium `@embedpdf/engine-runtime` `3.4.0`）。参见 [宿主注册兼容性](docs/known-limitations.md)。
- **轻量边界**：宿主依赖均通过 `peerDependencies` 声明，不包含用户配置、凭据、模型权重或第二套 DSH 运行时。

## 支持格式与能力

| 格式 | 原生文本 / 搜索与大纲 | 图像渲染（`view="image"`） | 便携导出（`export`） | 运行后端 |
| --- | --- | --- | --- | --- |
| **PDF** | 整篇或指定多页原生文字、版面/分栏/线条表格投影、PUA 与字体编码恢复 | 单页、多页（`pages`）或整篇光栅化，支持按次 `dpi` | `text`、`markdown`、`html`、`json`、`png`、`original` | 内置 Node PDFium |
| **DOCX** | 基于源位置的 WordGraph、表格、页眉/脚注/批注、OMML / EQ / MTEF / AxMath 公式、内嵌图片 | 内嵌图片（`docio://…/image.png`）、单页/多页或整篇 Office 布局页（`pages`、`dpi`） | `text`、`markdown`、`html`、`json`、`csv`/`tsv`（表格）、`png`、`original`、`xml`、`pdf`、`docx`、`odt` | 内置 Node worker（布局与转换需可选 `officeKit`） |
| **DOC** | 经 `officeKit` 归一化并带原始字段书签恢复；无 `officeKit` 时支持静态二进制正文兜底 | 内嵌/缓存图片与单页/多页 Office 布局页 | 同 DOCX | Node worker + 可选 `officeKit` |
| **PPTX** | 整份或指定多页文本、表格、图表、SmartArt、讲者备注、嵌入 Office 文档与 OLE 数学公式 | 单页、多页或整份源幻灯片图（`pages`、`dpi`，含隐藏页）与内嵌图 | `text`、`markdown`、`html`、`json`、`csv`/`tsv`（表格）、`png`、`original`、`pdf`、`pptx`、`odp` | 内置 Node worker（幻灯片渲染与转换需可选 `officeKit`） |
| **PPT** | 校验旧式容器并经 `officeKit` 归一化，结合原始二进制文本/OLE 证据交叉核验 | 源幻灯片图（`pages`、`dpi`）与内嵌图 | 同 PPTX | Node worker + `officeKit` |
| **XLSX** | 稀疏单元格记录、公式表达式与保存缓存、合并区域、批注、绘图、隐藏表、按需重算（`recalculated/`） | 精确选区（`sheet` + `range`）、整表已用区（`sheet`）、全部可见表（省略选择器）与打印页（`pages`、`dpi`） | `text`、`markdown`、`html`、`json`、`csv`、`tsv`、`png`、`original`、`pdf`、`xlsx`、`ods`（支持 `recalculate=true`） | 内置 Node worker（区域图、转换与重算需可选 `officeKit`） |
| **XLS** | 校验旧式容器并经 `officeKit` 归一化 | 工作表区域图与打印页 | 同 XLSX | Node worker + `officeKit` |
| **EPUB / AZW3 / MOBI** | 章节正文、元数据、注音（Ruby）、CSS/样式证据、嵌套表格、批注、内嵌图 | 内嵌图片（`docio://…/image.png`） | `text`、`markdown`、`html`（离线）、`json`、`csv`/`tsv`（表格）、`png`（图片叶）、`original` | 内置 Node worker（不含 DRM） |

> Sharp 仅在需要探测、裁剪或转码图像时按需加载。未安装 Sharp 原生库时，文档文字读取（含基于 PDFium 的 PDF 原生文字）仍可正常工作。

## 核心功能

- **统一 `read` 工具**支持 `lines` 选行、`pattern` 字面搜索、`regex` 正则搜索、`before` / `after` / `context` 前后文及 `view="outline"` 大纲。文档字面搜索包含 NFKC、大小写折叠、跨行软连接、注音与软连字符处理。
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

所有配置项均可直接在 DSH UI 中调整，也可通过 profile 配置补丁指定：

```yaml
- id: document-io
  config:
    recoveryMode: strict           # 默认严谨模式。heuristic 可推测未决字符，读值可能与图像不同
    maxInputBytes: 268435456       # 单文件输入上限（默认 256 MiB）
    maxDocumentPages: 2000         # 整篇读取/多页导出页数上限
    maxXmlDepth: 256               # XML/HTML/CSS 嵌套深度上限
    maxEmbeddedDepth: 4            # 嵌入 Office 文档递归提取深度（0 为禁用）
    enableWorksheetRangeImages: true
    renderDpi: 144                 # 渲染分辨率（24–2400 DPI）
    workerMemoryLimitMb: 0         # Worker V8 堆内存 MiB（0 表示按产物预算自动推导）
```

工作区数据隔离存放在当前会话工作区的 `.agents/docio/` 下：`cache/` 存放临时作业与 LRU 缓存，`resources-v7/` 存放已登记别名、版本快照与冻结资源叶，`export/` 存放默认导出目录包。

## 使用示例

`lines` 使用从 1 开始的闭区间。`-8` 表示开头 8 行，`40-` 表示从第 40 行读到末尾。每个选中页、工作表或矩形拥有自己的行号，`limit` 对整个响应生效。Word 指定页使用 Office 布局文本层。分组结果中的 `Source` 给出原文地址，`Next` 给出完整续读参数。普通文件在两次调用之间变更时，续读会要求重新查询。

```text
# 普通文本、按页筛选及跨工作表定位
read(file_path="src/index.ts", lines="1-8,25,40-")
read(file_path="notes.md", pattern="C++", context=2)
read(file_path="report.pdf", pages="2,5-7", regex="收入|利润", before=1, after=3)
read(file_path="notes.docx", pages="2", lines="-8")
read(file_path="budget.xlsx", sheet=["一月","二月"], range="B2:F18", field="formula", regex="^=SUM")

# 读取文档正文窗口与指定页
read(file_path="report.pdf", offset=1, limit=200)
read(file_path="report.pdf", view="text", pages="2")
read(file_path="notes.docx")
read(file_path="book.epub", offset=1, limit=120)

# 全文搜索与大纲导航
read(file_path="report.pdf", pattern="季度业绩", limit=20)
read(file_path="notes.docx", view="outline")

# 查看单页、多页、整篇短文档、内嵌图及工作表区域图
read(file_path="report.pdf", view="image", pages="1-3", dpi=144)
read(file_path="slides.pptx", view="image")
read(file_path="docio://slides.pptx/slides/2/figures/1/image.png", view="image")
read(file_path="budget.xlsx", view="image", sheet="预算")
read(file_path="budget.xlsx", view="image", sheet="预算", range="B3:F30")

# 读取指定工作表/选区与文档版本历史
read(file_path="budget.xlsx", sheet="预算", range="B3:F30", offset=1, limit=100)
read(file_path="docio://report.pdf/versions")

# 导出单文件、多文件目录、转换后的 Office/PDF 文件及重算工作簿
export(file_path="notes.docx", format="pdf", output="deliverables/notes.pdf")
export(file_path="notes.docx", format="markdown", output="docs/notes.md", assets="docs/notes-assets")
export(file_path="report.pdf", format="png", pages="1,3-5", dpi=144, output="outputs/pages")
export(file_path="budget.xlsx", format="xlsx", recalculate=true, output="outputs/budget-recalc.xlsx")
export(file_path="budget.xlsx", format="csv", sheet="预算", range="A1:F30", output="outputs/budget.csv")
export(file_path="book.epub", format="html", output="outputs/book-html", evidence=true)
```

## 诊断与开发

在安装包环境中运行自检，验证各内置解析器与图像渲染后端：

```powershell
docio doctor
```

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
