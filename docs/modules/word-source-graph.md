# Word 源图、投影和恢复

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 扫描、线程调度与包/XML 流式解析 | [word-scan.ts](../../src/word/word-scan.ts)、[word-reader.ts](../../src/word/word-reader.ts)、[word-worker.ts](../../src/word-worker.ts)、[word-package.ts](../../src/word/word-package.ts)、[word-xml.ts](../../src/word/word-xml.ts) | [word-reader.test.js](../../test/word-reader.test.js)、[word-package.test.js](../../test/word-package.test.js)、[word-scan.test.js](../../test/word-scan.test.js) |
| 源图构建、分批正文与 JSONL 存储 | [word-graph-build.ts](../../src/word/word-graph-build.ts)、[word-graph-builder.ts](../../src/word/word-graph-builder.ts)、[word-graph-store.ts](../../src/word/word-graph-store.ts)、[word-body.ts](../../src/word/word-body.ts)、[word-body-windows.ts](../../src/word/word-body-windows.ts)、[word-plain-paragraph.ts](../../src/word/word-plain-paragraph.ts) | [word-graph-build.test.js](../../test/word-graph-build.test.js)、[word-body.test.js](../../test/word-body.test.js)、[word-body-window.test.js](../../test/word-body-window.test.js) |
| 样式、编号、字体、符号与绘图/预览 | [word-context.ts](../../src/word/word-context.ts)、[word-fonts.ts](../../src/word/word-fonts.ts)、[word-symbols.ts](../../src/word/word-symbols.ts)、[word-drawings.ts](../../src/word/word-drawings.ts)、[word-images.ts](../../src/word/word-images.ts)、[word-preview.ts](../../src/word/word-preview.ts) | [word-context.test.js](../../test/word-context.test.js)、[word-embedded-font.test.js](../../test/word-embedded-font.test.js)、[word-images.test.js](../../test/word-images.test.js) |
| 公式与原 DOC 字段绑定 | [word-omml.ts](../../src/word/word-omml.ts)、[word-eq.ts](../../src/word/word-eq.ts)、[word-embedded-object.ts](../../src/word/word-embedded-object.ts)、[doc-binary-graph.ts](../../src/doc/doc-binary-graph.ts)、[doc-field-picture.ts](../../src/doc/doc-field-picture.ts) | [word-omml.test.js](../../test/word-omml.test.js)、[word-embedded-math.test.js](../../test/word-embedded-math.test.js)、[doc-native.test.js](../../test/doc-native.test.js) |
| 语义投影、证据窗口、路由与导出 | [word-projector.ts](../../src/word/word-projector.ts)、[word-projection-core.ts](../../src/word/word-projection-core.ts)、[word-projection-model.ts](../../src/word/word-projection-model.ts)、[word-render-text.ts](../../src/word/word-render-text.ts)、[word-render-portable.ts](../../src/word/word-render-portable.ts)、[word-resources.ts](../../src/word/word-resources.ts)、[word-resource-export.ts](../../src/word/word-resource-export.ts)、[word-evidence-windows.ts](../../src/word/word-evidence-windows.ts)、[word-source-evidence.ts](../../src/word/word-source-evidence.ts)、[word-source-xml.ts](../../src/word/word-source-xml.ts)、[word-export.ts](../../src/word/word-export.ts) | [word-projector.test.js](../../test/word-projector.test.js)、[word-resources.test.js](../../test/word-resources.test.js)、[word-evidence-windows.test.js](../../test/word-evidence-windows.test.js)、[word-routes.test.js](../../test/word-routes.test.js) |

## 读取线程、分批正文与源图存储

- `WordReader` 串行运行 `word-worker.ts` 线程（队列取 `maxQueuedJobs`，超时取 `totalTimeoutMs`，V8 老生代堆上限由 `resolveWorkerHeapMb(config, 'word')` 计算，空闲时间与内存条件由 `ReaderThread` 管理）。
- 包与解析预算取自宿主 `Config`（`maxInputBytes`、`maxArchiveEntries`、`maxUncompressedBytes`、`maxNestingDepth`、`maxArtifactBytes`、`maxImageBytes`、`maxImagePixels`、`maxEmbeddedDepth`）。
- **大文档分批正文与目录索引**：主 XML 解压达到 `1 MiB` 且满足简单故事条件时，`word/word-body.ts` 分批流式投影并写出约 128 KiB 分块的 `.wordlines` 文件，窗口读取只载入相交块。`word/word-projector.ts` 的 `indexResource` 对无预先 `body` 的 `index.txt` 采用按根块流式投影与二分标题区间归并；不含嵌入文档且进入大文档延迟正文或跳过正文构建分支时（`word/word-build-output.ts`），Worker 线程在源图驻留期间同步预投影 `index.txt` 并持久化至 `projections['index.txt']`，读取 `index.txt` 时复用已存投影。已校验的 DOCX 分块正文清单中无标题时，目录投影直接采用清单的正文总行数。
- **行式源图（`.jsonl`）**：`word/word-graph-store.ts` 首行保存图头，后续分块以模板压缩编码对象、表示与 issue。源图不拷贝 XML 正文与嵌入二进制载荷，按需经 `word/word-source-evidence.ts` / `word/word-source-xml.ts` 从已存包读取。
- **进程内缓存**：DOC 和 DOCX 工作进程按相同的 JSONL 源图格式写出数据。宿主校验 DOC 原件身份、图内引用和各项资产摘要后，按工作进程输出的原字节保存源图，同时将已解析的图交给缓存。`WordResources` 按 mount + artifact 摘要缓存至多 8 份深度冻结的源图或投影，累计计费上限为 `min(cacheMaxBytes, maxArtifactBytes)`，每次复用仍复核磁盘文件摘要。

## 语义建模与恢复边界

- [word-context.ts](../../src/word/word-context.ts) 解析样式链、主题字体、`rFonts` 字体槽与 ECMA-376 多级编号。对 Windows Symbol 专用 PUA 码位（`U+F020–U+F0FF`），在 `hint="eastAsia"` 且 `eastAsia` 非已知符号字体时优先路由至显式声明为已知符号字体的 `hAnsi`/`ascii` 槽位；含条件表格样式的单元格中，直接写在 run 级 `<w:rPr>` 上的 `rFonts` 槽位仍按直接格式优先级生效。段落样式用 `numId` 选择编号定义，对应级别取自抽象编号中的 `pStyle`。直接段落属性可指定 `ilvl`。脚注、尾注、批注与文本框作为独立故事。DOCX 的脚注、尾注与批注按各类定义的出现次序分配正整数地址，分隔符单独使用负序号。源编号只用于匹配，无法唯一对应的引用标记为未决。
- [故事投影](../../src/word/word-story-reading.ts) 组织作者、日期、回复关系、处理状态和文本框前后继。`word/commentsExtended.xml` 中的 `paraId`、`paraIdParent` 和 `done` 关联批注。至多 8 条批注时短批注随正文出现，索引列出线程。超过 8 条时正文标注局部序号，相邻且连续的序号汇成范围。`comments.txt` 列出各批注及其故事地址，外部故事导航另计其余内容。`<wps:txbx>` 与 `<wps:linkedTxbx>` 按组和序号串联，同一前续框兼作起点时合并地址。同一 `drawingLocator` 绘图容器下含 2 个及以上单段短文本子文本框时，正文投影将其标签收拢至该 `drawing` 标记中并保留各 `stories/textboxes/<id>/reading.txt` 独立可读。主正文存在显式 `<w:lastRenderedPageBreak/>`、`<w:br w:type="page"/>` 或 `<w:pageBreakBefore/>` 标记时，记录 `savedPage` 证据。
- **嵌入式图表、SmartArt、`w:altChunk` 与未解析节点**：`word/word-drawings.ts` 与 `word/word-graph-build.ts` 复用共享 `office/ooxml-charts.ts`、`office/ooxml-chart-fallback.ts`、`office/ooxml-diagrams.ts` 与 `mermaid-projection.ts` 提取 `word/charts/chart*.xml`（含现代 `chartEx`）的类型、坐标轴单位与格式化缓存数据表（无缓存图表在 `maxUncompressedBytes` 预算内回退读取图表关联的内部嵌入工作簿），以及 `word/diagrams/data*.xml` 的 SmartArt 布局语义、`sibTrans` 过渡文字、`diagrams/drawing*.xml` 文本回退与节点内嵌图片计数及 Mermaid `flowchart`（drawing 回退时输出缩进大纲），并在标头暴露单图隔离渲染路由 `figures/<K>/image.png`；`word/word-altchunk.ts` 在 `maxUncompressedBytes` 预算内对内部 `w:altChunk` 部件（静态 HTML/XHTML、`text/plain` 与内嵌 DOCX）执行只读静态正文提取或嵌入文档挂载（剥离脚本与样式，绝不访问外部目标）；其余矢量绘图节点归类为 `drawing`，正文直接内联 `[drawing figures/<K>/image.png]`；未解析 XML / 兼容性 / 外部 `altChunk` 节点归类为 `unresolved`（记录 `meta/objects/body/unresolved/<n>/record.json`）。
- 有可读系列的图表附带绘图地址。正文按系列条数、行宽与预览预算提供小表，较大的图表列出数据行数。`word/word-projector.ts` 按该对象的 `attributes.chart` 生成网格，`word/word-resources.ts` 导出 CSV、TSV 时从源图恢复表格数据。
- 原始 DOCX 的 `audio`、`video` 和 `media` 内部关系在源图中形成 `media` 清单。正文与分批窗口对单个原件给出 `media/<K>.<ext>`，多个原件共用 `media/index.txt` 导航，原件叶的文字视图列出部件名、大小和导出格式。
- [word-hyperlink.ts](../../src/word/word-hyperlink.ts) 从已保存的简单域或完整复杂域读取静态 `HYPERLINK` 地址和书签。域记录含原始指令、目标及执行状态，`links.txt` 按源图顺序汇集域目标和关系链接，标明对应源对象 ID。无法核实的目标通过 `WORD_LINK_TARGET_UNRESOLVED` 提示。
- **内容控件、字段、修订与隐藏内容**：`word/word-graph-builder.ts` 与 `word/word-drawings.ts` 解析 `w:sdtPr` 内容控件（`w14:checkbox` 勾选状态在正文输出 `[x]`/`[ ]`、`w:date/@w:fullDate`、`w:alias`/`w:tag` 及下拉候选项写入对象 `record.json`）、旧式表单域 `w:ffData`（`FORMCHECKBOX`、`FORMDROPDOWN` 还原真实勾选/选中值）、隐藏样式（`w:vanish`、`w:webHidden`、`w:specVanish`）以及隐藏绘图/文本框（`docPr/@hidden`、`cNvPr/@hidden`、VML `visibility:hidden`/`display:none`）；默认正文（`content="visible"`）仅输出当前可见内容（包含 `insert`/`moveTo`）；隐藏内容与删除修订通过通用的 `hidden/reading.txt`（`content="hidden"`）与 `all/reading.txt`（`content="all"`）读取。跨段复杂字段通过 `field-fragment` 保持物理段落归属。
- **公式、符号与嵌入文档**：读取线程内同步解码 OMML（`word/word-omml.ts`）、无缓存 EQ 字段（`word/word-eq.ts`）、嵌入 CFB 的 MathType/Equation Editor（`word-mtef*.ts`）与 AxMath（`word/word-axmath.ts`）；对非公式的嵌入 OLE 部件经共享 `office/embedded-document-payload.ts` 识别可读的 Office/PDF 文档并由 `word/word-resources.ts` 挂载至 `<word>/embedded/<name>`，在正文投影中按来源与对应预览图合并输出 `[embedded ...]` 标记并在 `embedded/index.txt` 与 `meta/report.json` 的 `embedded` 节记录清单；其余未注册静态解码器的 OLE 嵌入件经 `CompObj` 与已知 CLSID（如 ChemDraw `41BA6D21-A02E-11CE-8FD9-0020AFD1F20C`）识别对象类型；字体绑定符号与嵌入字体 PUA 共用 `font/symbol-maps.ts` + `font/font-pua-policy.ts`；`font/font-charset.ts` 对繁体中文 GDI 字符集使用 `big5-hkscs` 解码；正文投影经 `font/unicode-text.ts` 在拉丁词断行语境省略软连字符 `U+00AD`、在 CJK/数字语境还原为 `-`，CJK 兼容汉字与部首保留其源字符。
- [doc-binary-graph.ts](../../src/doc/doc-binary-graph.ts) 依据 [MS-DOC](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/) 从 `WordDocument`、表流和 `Data` 构图。[doc-binary-formatting.ts](../../src/doc/doc-binary-formatting.ts) 按字符位置定位 FKP 页和样式链，应用字符属性与片段修饰符。下划线、着重号、上下标、颜色、删除修订和隐藏文字使用 Word 共享投影。字体槽与 `sprmCSymbol` 参与符号映射。
- [doc-binary-results.ts](../../src/doc/doc-binary-results.ts) 关联原始域与结果字符。页眉页脚、脚注、尾注、批注、正文文本框和页眉文本框使用各自的字段表。解析器将局部字符位置映射到全局位置，再核对字段是否落在同一故事片段内，复用正文的格式与可见性判定。各段的字段按全局字符顺序共用 `binary/fields/N`。正文对象保存对字段的引用，字段记录按类型保存指令、可见性证据与缓存图片。普通域保留源类型与结果范围，短文字结果另存字面值。只有指令的页码域保留在字段清单，只有 EQ 指令的文本框按公式投影。顶层超链接的整个保存结果为一个嵌入对象时，解析器核验内外字段和对象身份。超链接由可见的结果对象绑定。指令含 HFD 时，[二进制链接解析器](../../src/office/binary-hyperlink.ts) 核对 Data 流内的记录与指令地址。HTTP 根地址的空路径与斜线写法分别保存在源记录中。`links.txt` 按目标合并，保留各来源位置。`issues.txt` 按影响与问题代码汇总，同组多次出现时给出一个源对象的记录地址。恢复读取的 CFB 元数据问题标为 `degraded`。居中叠印的圆圈和基线数字在对齐范围内投影为带圈编号。`SHAPE` 的空图框随同一结果内的绘图锚点存入定位信息。`INCLUDEPICTURE` 仅有空框时保留链接图片缺失标记。
- [doc-binary-drawings.ts](../../src/doc/doc-binary-drawings.ts) 将 `Word.Picture.8` 的主故事锚点归入同一画布，保留形状、填充和坐标。短标签随画布展示，文本框故事可单独读取。同一 DOCX 内的无名成对箭头在来源字节、符号和预览部件都相同时共用首次绑定，[嵌入清单](../../src/word/word-embedded-info.ts)给出出现次数和代表性预览，`meta/report.json` 列出逐次放置与各自的图片入口。[doc-binary-assets.ts](../../src/doc/doc-binary-assets.ts) 从可见且绑定明确的对象存储提取子文档。子文档与预览按摘要校验，`embedded/index.txt` 列出版本化入口，`meta/report.json` 记录封装方式。
- [doc-binary-lists.ts](../../src/doc/doc-binary-lists.ts) 读取列表定义、级别模板及覆盖值，数字文本由 Word 与 PPT 共享的 [office-numbering.ts](../../src/office/office-numbering.ts) 生成。[MS-OSHARED 编号格式](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oshared/57c8f7d4-1426-44e0-b58d-6fa1a5a81659) 映射到共用的 `formatNumber`。[doc-binary-tables.ts](../../src/doc/doc-binary-tables.ts) 以段落的表深度、单元格和行结束标记组装表格，按列定义、单元格宽度和合并标记记录行列跨度。
- [doc-binary-stories.ts](../../src/doc/doc-binary-stories.ts) 分出页眉、页脚、脚注、尾注、批注和文本框。脚注与尾注引用按 CP 对应到独立故事。文本框以形状编号与版面层匹配浮动对象。正文使用保存的域结果，`doc-fields.ts` 校验的 OLE 对象和 EQ 域按源位置投影。
- [doc-binary-images.ts](../../src/doc/doc-binary-images.ts) 按 PICF 及 OfficeArt 记录顺序提取行内图片。[doc-binary-drawings.ts](../../src/doc/doc-binary-drawings.ts) 以浮动锚点、形状树及图像库定位图片、文字与连接。一个形状和其文本框中的唯一图片具有相同摘要、尺寸与裁剪时，正文显示一个图号。二进制媒体以内容摘要寻址，按需生成预览。
- **图片预览、独立绘图渲染与布局 PDF**：无裁剪的受支持源图可直传原字节；需裁剪、BMP 或 WMF/EMF（Windows 经 Office 子进程 GDI+，跨平台经 `metafile-svg` + Sharp）按需生成内容寻址 PNG。对带源 XML 的 `drawing` 绘图对象（`figures/<K>/image.png` 或 `stories/<kind>/<id>/figures/<K>/image.png`），`word/word-drawing-render.ts` 与 `word/word-resources.ts` 按需构造去除页眉页脚引用并归零浮动定位偏移的隔离单图 DOCX 交由 `ctx.officeKit.renderImages` 渲染，动态加载 Sharp 裁去白边后缓存。图像说明将单图标记为 `isolated drawing`，并列出 `layout/index.txt` 作为独立文本框和周围图形的整页入口。Word 布局页经 `ctx.officeKit` 转为布局 PDF 后复用 PDFium 渲染页图与提取页文字（路由位于 `layout/` 下，多 DPI 缓存在规范 `layout/pages/<n>/image.png` 的 `variants` 中）。
- DOC 与 DOCX 共用正文、表格、图像、目录、证据与问题路由。首次生成布局时在布局记录中保存渲染服务代次。按原路径重新渲染时核对代次，带版本号的图像地址读取已固定的页面。
- `layout/index.txt` 每页一行，列出相对根地址的页图和文本路径，两项结构化引用都保留完整 URI。模型读取的首行使用页标，窗口内共享 Office 派生布局和源对象映射说明。`meta/report.json` 的 `layout` 节 记录布局级告警，`meta/layout/pages/<n>/report.json` 记录当前物理页的 PDF 文字诊断和提取警告。独立导出的布局页文字在首行包含派生布局说明。

Word 阅读、表格单元格和便携 HTML、Markdown 使用同一行内投影。只有空格的单下划线区域按整体换行。超出一行可用宽度时，正文和单元格阅读以 `[blank]` 表示该空位，来源范围覆盖各段空格。便携导出沿用原始空格和下划线。阅读视图按装饰边界核对文字颜色，统一的前景色由行首或表格标题承载。搜索和标题提取跳过生成的颜色标记，源文中的同形文字按字面量转义。混色文字和便携导出保留局部样式范围。达到行宽时按中文分词处理正文和相邻标点。仅含空白的样式段按可见效果保留下划线、删除线和高亮。只划词的下划线对空格无可见效果。角标边缘的普通空白移到标记外并保留来源，带可见装饰的答题空格保留装饰范围。[行内投影](../../src/word/word-inline-styles.ts)

旧 DOC 中，带单侧大括号的多行公式和浮动条件文本框分别按源对象投影。当同段或相邻段出现带关系符的短文本框时，`WORD_EQUATION_ADJACENT_TEXTBOX` 关联公式段与文本框的源行。

[嵌入对象](../../src/word/word-math-jobs.ts)在唯一 OLE 对象和完整正向预览由同一形状绑定时记录可读的绘图名称。图中文字按部件缓存，每次放置再核对图标模式、裁剪和预览的可用性。具名预览的文字以 `labels` 标出，窄行将文字移到对应图片之后。对象记录和诊断保留原始程序名、预览部件、文字图元位置和静态解码状态。

[图元公式](../../src/word/word-metafile-math.ts) 按媒体部件缓存解码结果，按当前图片框决定阅读方式。未裁切的行内矩形、VML 图片框和组合图中的标签分别保留所在位置。带有效 LaTeX 的图片在正文参与公式分隔、断行与搜索，静态图仍能从插图地址读取。单个缺少数据流的公式对象在 `ShapeID` 唯一指向同一 `w:object` 中的预览时，可采用预览中完整的 MTEF，原对象状态进入 `objectSource`。嵌套在 OMML `m:oMath` 内的完整嵌入公式对象（含 `Equation.3`、`Equation.DSMT4`、`Equation.KSEE3`、`Equation.AxMath` 及带 `wmf-mtef` 预览的缺流对象）由 [word-graph-builder.ts](../../src/word/word-graph-builder.ts) 解码后直接并入所属 OMML 的 LaTeX 与源文本表示。

[分段线图](../../src/word/word-drawing-bands.ts) 以水平线的纵坐标分行。至少三行、端点范围对齐、行中各段互不重叠且线条样式统一时，记录每行段数和同高度的独立标签。每段长度与全宽的整数等分吻合时附上近似比例。图中有明确四分之一转的多组垂直省略号按水平排列显示，详情保留各图片地址。独立的 VML 艺术字/水印（`v:textpath string`）由 [word-simple-shapes.ts](../../src/word/word-simple-shapes.ts) 提取为已表示文本，仅含 `v:shapetype` 模板定义或空内容的 `w:pict` 不生成未解析绘图对象。

## 主要 Word 资源路由

| 路由 | 内容 |
| --- | --- |
| `reading.txt`、`index.txt`、`issues.txt` | 主正文、标题与行区间、外部故事清单、按影响分组的问题。无标题时索引与大纲使用正文摘要 |
| `hidden/reading.txt`、`all/reading.txt` | 稀疏隐藏/删除修订摘录与原位完整上下文视图（含修订作者、日期与隐藏内容） |
| `tables/<K>`、`figures/<K>`、`equations/<K>`、`drawings/<K>` | 主正文的表格、插图、公式及图表数据。同一公式地址按工具选择 LaTeX 或保存预览，带结构的绘图地址按工具选择记录或可用图像 |
| `stories/<kind>/<id>/reading.txt` | `headers`、`footers`、`footnotes`、`endnotes`、`comments`、`textboxes` 各故事，故事内表格、插图及公式使用同一前缀 |
| `meta/report.json`、`meta/source-map.json`、`meta/ir.json` | 来源、诊断与覆盖率，逐行映射以及包含修订属性的完整源图 |
| `meta/objects/index.txt`、`meta/objects/<story>/<type>/<K>/record.json` | 对象目录及对象记录，包含源定位、表示、候选与恢复依据。嵌套符号和单元格保留 `symbols/<M>` 和 `cells/r<R>c<C>` 段。源片段位于 `source.xml`，单一嵌入源的二进制载体位于 `payload.bin` |
| `layout/index.txt`、`layout/recovery.txt`、`layout/pages/<N>/{reading.txt,image.png}`、`meta/layout/pages/<N>/{native.txt,report.json}` | Office 布局目录、恢复信息、派生页文字、页图与证据 |
| `binary/fields/`、`meta/objects/binary/` | DOC 的字段指令、缓存结果与存储证据 |

[word-routes.ts](../../src/word/word-routes.ts) 将源图中的 `body/` 与各故事键映射到公开路径，并从公开路径定位源对象。表格、插图记录使用 `meta/tables/<K>/record.json` 和 `meta/figures/<K>/record.json`。图片与单独的对象预览按故事分配插图序号。有结构记录的画布、图表、SmartArt 和二进制组合图使用各自的绘图序号。[word-image-routes.ts](../../src/word/word-image-routes.ts) 将插图序号关联到相应的源对象。[书签](../../src/word/word-bookmarks.ts)的正文目的地由段落归属和当前阅读的首个来源行确定。`bookmarks.txt` 和索引共用可读名称筛选。编辑位置和自动锚点名保存在源记录。`links.txt` 中引用自动锚点的内部链接按阅读行定位，标题与链接文字有差异时并列展示。重名、已排除或定位失败的跳转带未决说明。外部链接保留原地址和片段。

[保存的目录](../../src/word/word-contents.ts)按已绑定的 `TOC` 域、目录标题和各条目的级别排列。整组链接共享颜色和下划线时在正文中按列表表达，导出保留原始样式。`forms.txt` 和表单计数共用值控件识别，包括文本、勾选、日期、下拉选项以及有存值的 `ffData` 域。目录与页码的结构容器沿所属段落阅读。

[页码域](../../src/word/word-page-fields.ts)按页眉、页脚及其文本框中的可见 `PAGE`、`NUMPAGES` 和 `SECTIONPAGES` 标明保存值。DOC 通过相同故事的已接纳结果字符范围绑定，DOCX 通过字段和结果段落绑定。外部故事清单按页眉页脚归并其中独立呈现的短文本框，跨框续接保留链路。批注信息行和文本框续接行参与内容行号计算。

[字段阅读](../../src/office/office-field-readings.ts) 将相同目标的超链接合并，保留可见文字、位置和出现次数。表单优先显示字段别名与当前值。正文的未决标记说明对象类型和 `issues.txt` 入口，问题明细按来源给出记录路径。预览的详情与恢复依据由同一个对象记录提供。分页、图片与链接的源编号仍在结构记录和源映射中。

[图片读取](../../src/word/word-drawings.ts) 从所属图片节点取文字。单图容器可提供外层说明，多图容器按图片子树分别取值。在简单内联图的宽、高均不超过 12 磅、静态 PNG 各边不超过 64 像素且源数据至多 128 KiB 时，[像素检查](../../src/word/word-images.ts) 可核实整个图像完全透明。满足结构、像素及内容条件的空占位保存在对象记录、原位审阅视图和源图地址中。

## DOC 组合图

[二进制绘图](../../src/doc/doc-binary-drawings.ts) 将 FSPA 锚点、故事层和形状 ID 连接到 OfficeArt 记录。组坐标系由 `OfficeArtFSPGR` 提供，子锚框按编组层次和水平、垂直翻转换算为相对外框左上角的 twip 坐标。原记录偏移、锚点、编号与形状类型保存在对象记录。`Word.Picture.8` 中属于同一段落的独立锚点按共同坐标原点归入外接框，层叠顺序来自 OfficeArt 记录。锚框、形状、方向和坐标有效时，这组笔画构成单独可读、可渲染的示意图。

[成对的单边箭头](../../src/office/paired-arrows.ts)由两条等跨度平行线和两条分别相接、朝向相反的斜线构成。DOC 的 OfficeArt 记录与 DOCX 内[完整的 WMF 预览](../../src/word/word-picture-sign.ts)分别核对几何。图形直接转写为 `⇌` 或 `⇋`，原始字符仍能区分 `⇔` 等符号。

[浮动符号排布](../../src/word/word-sign-layout.ts)按段落归属、画框位置、尺寸、重叠情况和空位数匹配同一行的显式留白。一个空位对应一个符号且各项检查一致时，符号进入原句。表格在固定布局、表格缩进与列宽可定位且整行未合并时，对明确允许浮在单元格外的图片按两个可能的水平原点核对列边界。候选列一致且只有一个空位时，符号随该列交付。其余情况保留浮动图片的地址和标签。

[几何记录](../../src/doc/doc-drawing-geometry.ts) 支持直线、直连接线、矩形、椭圆、图片、短文本框和[自由路径](../../src/doc/doc-drawing-path.ts)。路径核对顶点表、绘制指令和编辑标记，输出移动、直线、三次贝塞尔曲线和闭合指令。可定位组的每个可见成员都有可核验的锚框和受支持的图形类型。坐标越界、旋转、图形缺失或含超过四个段落的文本框时保留源记录及原文。正文以浮动示意图标记图组。短标签按形状编号绑定，多行标签在图内保留分行。组合图内的原始图片在 `drawings/<K>` 的图形记录中保留独立的 `figures/<N>` 地址。

[组合图阅读](../../src/word/word-drawing-reading.ts) 用框中心和共用的行带排序组织标签，独立的竖列从上至下读，横排从左至右读。正文含位置提示和图组地址，`read drawings/<K>` 给出各组标签、图中原件和几何说明。[标记](../../src/doc/doc-drawing-marks.ts) 按线端类型和翻转后的坐标表示方向，将尺寸相近且唯一配对的同心短线归为交叉标记。[轨迹](../../src/doc/doc-drawing-traces.ts) 从等间距的双向线组或折返路径识别网格。横向单调的开放路径按贝塞尔纵向极值概括主要升降。唯一的水平箭头覆盖轨迹全部横向范围且分段端点与极值均偏离该直线时，按上下侧变换计交叉次数。精确坐标、控制点和样式保存在绘图对象记录。

[绘图投影](../../src/word/word-source-diagram.ts) 为 `read_image` 和 PNG 导出准备同一图组。图中公式使用相应文本框内的唯一已解码公式和已保存预览，独立的符号前缀来自同一文本框。[图形渲染](../../src/doc/doc-drawing-render.ts) 按源坐标生成带简化样式的示意图。标签留在自己的框内，未放入的标签由图像回执标识。图形的精确版面与外观仍记为未核实。

## 画布连接

[画布解析](../../src/word/word-canvas.ts) 在选中的 WordprocessingCanvas 中读取形状及连接点。画布与演示稿共用 [DrawingML 坐标读取](../../src/office/drawingml-frame.ts)。无绑定的线段和矩形、椭圆按各级坐标系、翻转、填充和轮廓构成示意图。几何明细区分同心圆、沿基线的等距斜纹和箭头，箭头符号表示方向，括号表示所在区域。带连接点的图保留连接记录。正文以 `drawings/<K>` 提供关系明细，节点文字取自已准入的文本框内容，独立的旁置文字保留为未绑定标签。画布按唯一来源编号逐个绑定可读标签，含有复杂段落和资源的文本框保留自己的正文。同一兼容块有独立 VML 表示且文本序列核对一致时，隔离图可采用保存的 VML 并标记来源。

[VML 图像判定](../../src/word/word-vml.ts) 区分矢量形状上的空白 `imagedata` 属性与图片框、图片填充及带图像来源的节点。[独立图形](../../src/word/word-simple-shapes.ts) 将简单直线、箭头和纯色矩形表示为形状说明。细长的填充矩形按方向描述为线，VML 的环绕属性参与位置核对。DOC 以 [Spa](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/26fcafc0-554b-46bc-aebf-c755276c77a4) 的坐标和 OfficeArt 端点、翻转还原单线。DOC 和 DOCX 中以栏和段落为原点的水平实线箭头可落在带括号的两项之间。匹配依据包括唯一的大段空白、箭头跨度和起点。独立文本框沿用其段落归属。带备选内容的图形按形状、方向、颜色类别和尺寸核对两个分支。相邻浮动图形按类别计数，段落里的浮动图形和正文分行。多个单元格中的水平线共用表头图例，符号位于源锚点。DrawingML 中的 `wrapNone`、`wrapTopAndBottom` 和已核验的 VML 无环绕浮动对象在锚定段落后显示。关系表中的独立图建议按可用服务和已交付图像选择。Word 索引将标题投影为纯文本，按正文行范围汇总表格、图片和公式。问题计数位于 `issues.txt` 的清单项。Word 文档的显式分页标记以 `saved-page` 保存在对象明细。派生版面的页序来自当前渲染产物。SmartArt 使用绘图所属 story 与数据部件的关系查找伴随图，未确定的对应关系保留已解析的数据模型。画布从可读文本框取得节点和连接线的文字。`drawings/N` 返回连接关系与独立文本，非表格内的短图同时进入正文。Mermaid 图在 Markdown 中使用代码围栏，在 HTML 中使用转义的 `code` 元素。

[VML 组合图](../../src/word/word-vml-layout.ts) 按 XML 实例关联文本框与图片，将各级组的原点、比例和翻转变换到整图的局部坐标。[数值路径](../../src/word/word-vml-path.ts) 记录线段与三次贝塞尔曲线。整图在正文显示图注、要点和 `drawings/N`。读取该地址获得位置、图形与子图地址，图像读取使用同一地址取得独立绘图。完整投影的布局核对信息保留在问题清单，几何记录不完整的绘图另有局部提示。

[图形阅读](../../src/word/word-drawing-reading.ts) 根据连续且对齐的图注和贯通空隙划分[并列图](../../src/word/word-drawing-panels.ts)。[坐标轴](../../src/word/word-drawing-axes.ts) 按相交箭头、轴端文字及刻度顺序归组。[数据点](../../src/word/word-drawing-plots.ts) 按点位、连续线段和线上箭头描述趋势或带位置提示的路径。[几何分析](../../src/doc/doc-drawing-marks.ts) 共用 DOC 和 DOCX 的网格、符号及同心圆识别。[曲线走势](../../src/doc/doc-drawing-traces.ts) 使用横坐标单调性、纵坐标极值和横轴覆盖范围，正文用箭头表示从左到右的升降，明细给出文字说明。
