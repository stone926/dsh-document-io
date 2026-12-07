# 资源与固定窗口阅读

| 职责 | 主要源码 | 代表测试 |
| --- | --- | --- |
| 资源协调、绑定与版本管理 | [document-resources.ts](../../src/document-resources.ts)、[resource-binding.ts](../../src/resource-binding.ts)、[resource-registry.ts](../../src/resource-registry.ts)、[version-list.ts](../../src/version-list.ts)、[embedded-office-resources.ts](../../src/embedded-office-resources.ts) | [resources-v4.test.js](../../test/resources-v4.test.js)、[alias-revisions.test.js](../../test/alias-revisions.test.js)、[version-list.test.js](../../test/version-list.test.js) |
| 阅读事实、语义与窗口候选 | [reading-facts.ts](../../src/reading-facts.ts)、[reading-semantics.ts](../../src/reading-semantics.ts)、[reading-navigation.ts](../../src/reading-navigation.ts)、[resource-window.ts](../../src/resource-window.ts)、[resource-projection.ts](../../src/resource-projection.ts) | [core-facts.test.js](../../test/core-facts.test.js)、[core-facts-regressions.test.js](../../test/core-facts-regressions.test.js) |
| PDF 原生文字提取与页级路由 | [pdf-worker-client.ts](../../src/pdf-worker-client.ts)、[pdf-worker.ts](../../src/pdf-worker.ts)、[pdf-resources.ts](../../src/pdf-resources.ts)、[pdf-routes.ts](../../src/pdf-routes.ts)、[pdf-reading-artifact.ts](../../src/pdf-reading-artifact.ts)、[pdf-native-*.ts](../../src/pdf-native-extraction.ts)、[pdfium-engine*.ts](../../src/pdfium-engine.ts) | [pdf-document-reading.test.js](../../test/pdf-document-reading.test.js)、[pdf-native-projection.test.js](../../test/pdf-native-projection.test.js)、[pdf-native-service.test.js](../../test/pdf-native-service.test.js)、[pdfium-public-reading.test.js](../../test/pdfium-public-reading.test.js) |
| 窗口、搜索与大纲展示 | [presentation/window.ts](../../src/presentation/window.ts)、[presentation/search.ts](../../src/presentation/search.ts)、[presentation/outline.ts](../../src/presentation/outline.ts)、[presentation/search-projection.ts](../../src/presentation/search-projection.ts) | [adapter.test.js](../../test/adapter.test.js)、[host-contract.test.js](../../test/host-contract.test.js) |

共享 `reading-semantics.ts` 管理抽取告警与阅读影响计数。图片格与无原生文本页属于 deferred-visual，未解码符号等抽取损失属于 degraded。阅读窗口通过结构化事实和相关注记提示已知损失，完整明细保存在诊断资源。PPTX 的 `compatibility-audit.json` 保存字体映射、slide/notes 页序和空公式来源，`source-map.json` 的 layout 保存坐标准入与来源顺序边界。

资源读取由 [document-resources.ts](../../src/document-resources.ts) 协调，持久化由 [resource-registry.ts](../../src/resource-registry.ts) 承担。[reading-facts.ts](../../src/reading-facts.ts) 提供行范围、单元跨度、版本字段和诊断 DTO 转换。

[resource-binding.ts](../../src/resource-binding.ts) 处理来源绑定、后端和配方识别、路由解析和版本选择。[resource-window.ts](../../src/resource-window.ts) 生成窗口候选与搜索、大纲共用的叶摘要。[resource-projection.ts](../../src/resource-projection.ts) 生成结构化正文、图表资源和幻灯片叶，并由 [workbook-resources.ts](../../src/workbook-resources.ts) 生成工作表叶、详情和重算资源。[portable-export.ts](../../src/portable-export.ts) 根据已绑定叶准备可移植导出并调用相应格式的导出实现。

## 阅读事实

文本叶除正文行外保存三类结构化事实，类型定义见 [resource-types.ts](../../src/resource-types.ts)。

| 事实 | 字段 | 含义 |
|---|---|---|
| 告警 `ResourceAlert` | `code`、`message`、`severity`，可选 `unit{kind,index}`、`source`、`impact`、`count`、`lines[{start,end}]`、`params` | `unit` 为 page/slide/sheet/section 及其序号，`source` 标识触发告警的表格或电子书章节，`impact` 取 blocking/degraded/deferred-visual/none，`lines` 为该叶内的闭区间行范围 |
| 引用 `ResourceReference` | 资源目标与 `inline`、可选 `lines`、`scope: 'document'`、`role: 'navigation'` | `inline` 为真表示正文的 marker 或某一行已指明该资源；`lines` 把引用绑定到携带它的行；`scope` 标记属于每个窗口的整叶导航，`role` 标记内部导航链接 |
| 单元 `TextUnits` | `kind`、`total`、`spans[{unit,startLine,endLine,label?}]` | 跨度按行号升序且互不重叠；不在任何跨度内的行不属于任何单元 |

`extractionAlert` 把 `metadata.warnings` 的字符串转成告警：带 code 前缀的形式保留其 code，带 JSON 证据的形式从 `slide` 取得单元、从 `characterCount`/`objectCount` 取得 `count`；`Slide N:`、`TABLE_GEOMETRY_UNVERIFIED: slide N`、`Physical page N:` 形式取得单元；没有 code 的固定句式按句首匹配到各自的 code（如 `COVERAGE_LAYERS`、`OFFICE_SUBPROCESS_DISABLED`、`PPTX_COMPAT_NORMALIZED`、`WORKBOOK_CACHE_UNVERIFIED`、`WORKBOOK_OBJECTS_UNINTERPRETED`），带计数的句式把计数写入 `params`，其余句子为 `EXTRACTION_COVERAGE`。网格投影告警经 `gridCoverageAlert` 取得 `NORMALIZED_STYLE_BLANKS`、`GRID_CELL_PREVIEWS` 等 code，其余为 `GRID_COVERAGE`。`warningFamilyCodes` 列出句式表产生的全部 code。`MATH_OBJECT_NOT_DECODED` 与未映射符号、空公式等同属 degraded。

各投影在生成时写入相应的行范围、计数及单元。

- PPT/PPTX 根阅读按块的首个页位置折叠出 slide 单元。根和单页的 `total` 为源幻灯片数，正文跨度与可读取的页来自已记录集合。表格投影告警带表格对象 ID、正文中表格的行范围和已知的 slide 单元。单页把有交集的引用和告警范围重定位到本叶行号，再用筛选出的告警计算质量。根阅读的行内损失超过 64 段时省略告警范围，单页从自身的损失块重建范围。
- 工作簿根阅读的每个工作表从其工作表标记到最后一条单元格记录是一个 sheet 单元，序号为工作簿内的表序号（与 `sheets/sN` 一致），`label` 为表名，`total` 为全部工作表数；工作表叶是一个单元。
- 电子书根阅读的每个 spine 章节是一个 section 单元，`label` 为章节标题，`total` 为 spine 章节数。根阅读为解析器指出的章节各保留一条告警，`source` 为 `sections/N`。补充章节有来源和可用的行范围。`EBOOK_ACTIVE_CONTENT_OMITTED` 在 `params` 中记录该章节被省略的元素种类。章节叶优先采用自身的告警事实。正文的 `[image N]` 编号对应资源根下的 `body/figures/N/image.png`，可读取的图片引用标为 `inline`。
- PDF 保留 `pageSpans`，`pdfUnits` 把它呈现为 page 单元；页级诊断告警带所属页；页图引用绑定到该页的行，page-index、source-map、data、diagnostics 等 sidecar 为 `scope: 'document'`。
- Word 问题分组告警带 `impact`、`count` 以及其来源对象所在的行范围（范围超过 64 段时不保存）。对象标记使用相对于资源根的预览、恢复或故事叶路径，引用绑定到标记所在行并标为 `inline`。`table.html` 把标记、链接及对应证据绑定到各自的 HTML 物理行。窗口附加的 inventory、issue ledger、source-map 导航为 `scope: 'document'`。

长行折行时，块、单元跨度和引用行范围按同一映射重算。窗口依据已记录的行范围与 `scope` 选取相交引用和整叶导航。无行范围和 `scope` 的引用保存在叶证据中。

`DocumentService.readResource` 经 `DocumentResources.read` 返回 [WindowCandidate](../../src/read-window-types.ts)。候选包含当前叶的 URI、根 URI、路径、来源、行号、总行数、版本号、页或工作表选择、结构化标题事实，以及裁剪到候选范围的单元。候选按显式 `limit` 或配置的 `readLimit` 取行，并以原始 `N: text\n` 的 UTF-8 字节数检查 `readMaxBytes`。存在正文时始终交付第一行，供展示层按需截短。候选携带去重的叶告警和范围相交或整叶有效的引用。可视对象数取自当前阅读的计数，独立证据叶不继承全文计数。PDF 的缺文字层页数也按当前阅读的页集合统计。中途进入工作表时，候选可携带表标记、首个完整源行和从上方延伸到当前源行的合并值。

## 绑定表示

所有格式使用文件名作为公开别名，例如 `docio://报告.pdf/reading.txt` 和 `docio://book.epub/reading.txt`。顶层别名按工作区内的来源标识 `sourceIdentity` 与文件系统提供者的 `world` 分配。顶层 PDF 另计会话的 `scope`。别名保留可见 Unicode，空白、URI 分隔符以及 `!'()*` 按百分号编码，解析时只解码一次。同名来源按父目录名或数字序号消歧。

每次调用由宿主重新授权原来源，`bind` 核对来源身份并取得字节快照。私有状态绑定来源路径、身份、内容摘要、执行 world 和阅读配方，PDF 另含 scope。PDF、PPT/PPTX 和 XLS/XLSX 的页、幻灯片、表和范围共享该状态，选择由叶路径表示。首次文字绑定登记解析后端身份，图片读取可独立登记渲染结果。公开别名为其内容状态分配递增版本号，并以版本索引指向对应的私有 mount；来源变化前普通 URI 选择当前版本且外显地址保持未版本化，首次观察到来源字节变化后，普通 URI 的返回地址固定到当前版号。`versions/N/` 始终选择指定版本。已观察过的来源字节可复用其私有 mount，同时保留别名的版本历史与叶行号。已从来源移除的叶由所属格式报告资源或范围错误。

当一个此前登记的公开别名观察到来源字节变化时，会把一次性内容变化提示记入该别名的持久状态。当前版本的下一次成功文档读取在 `<content>` 的第一行输出 `(Note: The document content has changed.)`。首次变化时，提示后附一次版本历史和固定版号 URI 的使用说明；同一别名后续变化只输出通知。文本、搜索、大纲及图像读取（包括 `read(view="image")` 和 `read_image`）共用提示。每个别名对每次观察到的变化只显示一次，状态在重启后保留。历史版本读取、`/versions` 列表和导出不消费提示；初始登记和仅读取配方变化不产生提示。失败读取不消费提示。结果始终报告 `source.version`；固定版号读取始终提供 `source.versionRoot`；普通别名读取在首次观察到来源字节变化后提供该字段。`resourceUri` 和 `window.next.file_path` 在此之前使用稳定未版本化别名，之后包含所选版本。

PowerPoint 的 `embedded-documents/index.txt` 和 `slides/N/embedded-documents/index.txt` 列出各自阅读范围内可独立打开的嵌入文档。同目录的 `data.json` 保存每处形状、包内关系、载荷摘要及可取得的原文件名。正文标记和索引在子文档版本为当前版本且其别名未观察到来源字节变化时使用稳定子文档地址；历史版本的归档和原始来源 JSON 使用固定版号地址。宿主接受嵌入文档地址及其显式 `/reading.txt` 路由，两者指向同一个阅读叶。保存的对象预览仍是独立图像资源。

子文档按父来源身份、父别名、格式和嵌入对象地址确定身份。OLE 保存且在演示稿中可验证为唯一的原文件名直接作为地址。无名、重名或无法确认唯一性的对象使用 SHA-256 前缀和实际格式后缀。旧式 PPT 转换副本中可核验的 OOXML 子文档按排序后的成员名和展开内容计算地址摘要，其他载荷按实际字节计算。实际保存的子文档字节另有完整 SHA-256 用于校验。摘要路径从 12 位前缀开始，地址冲突时使用更长的前缀，同一地址可供多个放置位置引用。

嵌入文档登记保存最外层演示稿的来源身份、world 和内容摘要。访问子文档时，宿主重新授权最外层演示稿。带版号的子文档地址选择已校验的保存载荷。普通子文档别名还核对父文件的当前摘要。父内容再次出现时，注册表通过有界索引恢复关联的子文档快照并为当前绑定分配新版本。父内容尚未登记时，父文档读取提取并验证子载荷后建立关联。历史父版本可以按需登记子版本并保留现有的当前版本指针。首次打开子文档时由相应 Office 阅读器生成正文与子资源。演示稿中完整子文档的递归深度由 `maxEmbeddedDepth`（默认 `4`）控制。

`docio://<mount>/versions` 是有界纯文本分页读取，包含完整 read metadata。宿主先执行一字节读取权限探测和实时来源 stat；列表读取授权的别名索引，列出已提交版本、可调用根 URI 和当前标记，不解析文档内容、不包含来源摘要、不观测或切换版本，也不消费内容变化提示。文本窗口通过 `offset` 与所选版本的固定行号续读。`window.next.file_path` 标识同一叶与版本。Word 的持久化投影使用内容寻址的产物名，按需投影的叶使用源图身份、投影选项或它所呈现的状态摘要。其他格式使用叶或 journal 的 digest。历史版本保留原有内容与行号。

登记的阅读配方版本或 Office 输入策略变化时，顶层别名可重新建立表示并保留所选路由。历史版本仍对应其已保存的来源表示。

Word 的 `meta.json` 按记录排版较长的书签和分节清单，对象键、值、来源定位和顺序与源图一致。Word 的 `coverage.json` 保存源职责数、已表示与未解决的计数、未解释部件数及可读故事边界，`issues.txt` 保存逐项问题。窗口标题使用结构化的绘图残留数与纯视觉对象数。正文内联短文本框、脚注、尾注和批注，文档注记引导读取 `index.txt` 中的其它故事。

解析健康身份按有效格式缓存在服务内。Word 核对源图与数学配方，演示稿核对解析器和影响提取的预算，PDF 原生文字与页图分别取得后端身份。通过原文件路径读取 PDF、演示稿或工作簿的文字时，若解析器指纹与已登记的指纹不同，服务为当前指纹登记独立表示版本。通过原文件路径读取图片时可复用来源和配方相符的当前版本。

## PDF 原生文字

[pdf-worker-client.ts](../../src/pdf-worker-client.ts) 通过 `WorkerSupervisor` 调度 [pdf-worker.ts](../../src/pdf-worker.ts) Node 子进程，执行超时或取消时终止该进程。[pdfium-engine.ts](../../src/pdfium-engine.ts) 调用 `@embedpdf/engine-runtime` 提供的平台 PDFium，运行时也提供 WASM 变体。后端身份包含实际加载的运行时和二进制摘要。`raw.json` 的每个物理页以 `text` 保存用于阅读的逻辑文字。源声明改变 PDFium 提取结果时，`nativeText` 保存替换前的提取文字。字符索引补回范围接口遗漏的源字形，映射不确定时记入诊断。物理页和图形状态的裁切边界参与筛选。[pdf-native-extraction.ts](../../src/pdf-native-extraction.ts) 生成阅读与诊断产物。原 PDF 和 Word 布局 PDF 使用同一提取器，图像在同一 Node worker 中独立于正文提取执行。

PDF 文字 worker 从源快照的末次交叉引用开始，沿增量修订链定位生效的页、内容流、Form 和字体对象。声明解析使用已安装的锁定依赖 `@cantoo/pdf-lib` 提供的单文件分发，后端指纹包含该分发文件的内容。来源明确的 `/ActualText` 按其覆盖范围替代一次。结构元素通过物理页和标记内容编号（MCID）关联到相应内容。替代文本与原生文字一致时保留原生行的位置。文字显示操作使用当前字体的 Encoding 确定字符码边界，再按该字体的 `/ToUnicode` 解码。一个源字符码可对应多个 Unicode 字符。阅读、搜索和文字导出使用同一份逻辑文字。

对于使用内置编码的嵌入式 Type 1 符号字体，PDFium 报告映射错误且源 `/ToUnicode` 未声明该字符码时，插件核对字体描述符的 `/CharSet` 和字体程序明文段的编码赋值。两者确认的求和字形映射为 `∑`，`parenleftbig`、`parenrightbig` 分别映射为左右圆括号。页 `data.json` 的 `Type1Encoding` 记录指向正文操作、操作数字节、字体程序和编码赋值位置，同时保留原生文字。 [字体程序编码](../../src/pdf-native-type1-encoding.ts)

[pdf-native-raster-mask.ts](../../src/pdf-native-raster-mask.ts) 对均匀底色和非空灰度软蒙版的图像 XObject 解码有限范围内的蒙版像素。PDFium 对象序列与源绘制操作匹配后，图像矩阵、Form 矩阵、凸四边形裁切和物理页范围共同定位蒙版边界。上方区域和相邻文字间隙以已有横排正文几何为依据。每个匹配区域的绘制对象路径、源流位置、蒙版像素尺寸及页坐标保存于页 `data.json` 的 `rasterRegions`。正文的 `masked-raster-regions` 生成标记汇总这些视觉证据并给出页图入口。该标记保留原有逻辑文字和文字损失统计。

[pdf-native-visual-coverage.ts](../../src/pdf-native-visual-coverage.ts) 使用可见图像对象的覆盖范围和文本密度识别图像页，也根据不可见文本或已识别的 OCR 字体报告扫描图上的文本层。覆盖稀疏文字的大片图像和独立插图在阅读中带有页图入口。PDFium 在页和轴向对齐的 Form 中提取闭合描边框，框内同时有较大的图像和连续完整的正文行时以 `[figure N text]` 和 `[end figure text]` 标记来源边界。页数据保留框坐标，续读窗口可带回图中文字起始标记。

`data.json` 和导出的页记录以 `declarations` 保存已核对的声明。每项的 `nativeRange`、`logicalRange` 分别定位到本页原生提取文字与逻辑文字，单位为 UTF-16，区间左闭右开。范围长度允许为零。源证据包括页对象、调用位置、对象路径，以及标记范围或字体、CMap、操作数和实际字符码。`source-map.json` 中的 `declarationRange` 是当前逻辑源行对应的页内声明索引区间，续行沿用折行前的源行范围。无法定位的声明沿用 PDFium 文字。页诊断的 `declarationIssues` 分别记录未绑定的替代文本、未完全绑定的文字显示操作，以及源文件或结构树检查是否可用。跨页结构声明按涉及的物理页计数。

阅读投影规范化换行、按四列制表位展开 TAB、转义指定控制符和保留页标记，并按 UTF-16 行宽折行。字符证据能够逐字复原整页文本时，投影才使用其字形位置和字体证据。正文存在倒序且连续横排有几何证据时，投影按视觉行的垂直位置恢复正文顺序。相邻视觉行的横向范围相交，同一视觉行内的小间隔片段共用基线并在源次序中相邻。顺序编号的中文列表由完整条目的编号和文字位置提供相邻列的对齐证据；同一视觉行内落在对应位置的独立编号和文字保持原生行并相邻显示。其余情况采用原生正文行顺序。`source-map.json` 的 `sourceLine` 和 `single-horizontal-flow` 或 `aligned-numbered-list` 证据记录重排行的原生位置和依据。对字形共用基线且位置连续的横排中文行，投影根据字形横坐标恢复行内次序，`horizontal-glyph-order` 规则和值 `inlineSourceRangesUtf16` 记录重排前文本的范围及其呈现顺序。有明确标签且有位置证据的页边信息移到页末。私用区码位按可绑定的字体程序或该字体的编码表解码，未解析的码位在正文以可见标记呈现。`source-map.json` 区分源文字与生成内容，文字定位粒度为 `physical-page-only`。完整处理表示已处理所请求的物理页，诊断记录已知的文字层损失。

[pdf-native-panels.ts](../../src/pdf-native-panels.ts) 使用页级独立描边矩形和分隔间距识别成组小片。边框尺寸和横纵对齐一致，文本须能依据字形位置唯一落入各小片或页边。投影逐行从左到右输出小片，使用 `[panel n]` 表示边界。同一原生行跨多个框时按原生 UTF-16 范围分片。位置一致的重复页脚放在所属小片的内容之后，纸面下方页边信息有单独的 `[page-margin]` 标记。来源映射记录小片边框、各片段的原生行、范围和坐标。产物校验核对片段的文本转义、换行与源文字覆盖。

页级不透明填充矩形构成横纵表格线时，[pdf-native-ruled-geometry.ts](../../src/pdf-native-ruled-geometry.ts) 按真实交叉处的绘线宽度衔接分段边界。网格按可验证的内边界确定矩形单元格。表格续页上方的竖线齐起时，齐起位置可以界定没有上横线的首行。单侧外框终止在全宽横线上时，闭合部分可单独投影，其余文本沿用原生行。[pdf-native-ruled-table.ts](../../src/pdf-native-ruled-table.ts) 根据绘线与字形范围确定单元格，使用明确的矩形裁切核对跨越描线中心的字形。表格按物理行输出，空单元格保留槽位，多基线文字以 `<br>` 分隔，合并单元格显示 `rowspan` 和 `colspan`。`source-map.json` 中的 `ruled-table-row` 保存物理行范围、纯空白行数、合并信息及逐项来源，来源片段使用一基逻辑源行号与行内 UTF-16 半开区间。同一原生行的不同片段可归入多个物理行，整表校验源文字覆盖和合并关系。页诊断记录投影的表格行数。边界不完整、文字归属不明确或超出行宽预算时使用原生行投影。

[pdf-native-inline-styles.ts](../../src/pdf-native-inline-styles.ts) 从字号、基线、字重、红色填充及独立横线提取上下标、粗体、红字、下划线和填空线证据。`source-map.json` 的 `inlineStyles` 记录生成注记在源行或框内片段中的 UTF-16 半开区间，`softHyphens` 记录 PDFium 标识的断行连字符在投影行中的位置。搜索使用这些位置生成去断词连字符的匹配，返回原来的阅读行。生成页标记和视觉提示从源映射中识别。框内片段和规则表位于各自的搜索区段。

[pdf-native-flow-order.ts](../../src/pdf-native-flow-order.ts) 依据标题、连续题号、分值合计和相邻得分横线识别与主文分开的评分栏。匹配的评分栏在相邻主文之后按物理行输出，原始行号保留在源映射中。

页数据的 `fontTrustIssues` 记录可疑的 Unicode 映射和字体资源身份。页级提示说明可能存在乱码，能把来源字体绑定到含可显示字形的原生文字范围时，读文使用 `data-pdf-encoding="unverified"` 标记对应范围。

按已知编码表解码 PUA 时，PDFium 的来源字体和基础字体声明须一致。对可定位的未嵌入 Base 14 Symbol 和 ZapfDingbats 操作数，源字节或显式编码差异中的字形名提供候选读法。对于嵌入字体的按名称查表路径，插件还核对重新载入的字体程序的 PostScript 名称。按程序中的字形解码时，插件将文字操作数绑定到页内文字对象，并核对 PDF 字体流和 PDFium 已加载程序的摘要。Identity-H/V 的 CIDFontType2 通过恒等映射或 `/CIDToGIDMap` 流取得实际字形 ID，再用该字面的 Unicode cmap 或 `post` 名称解码。字形在 Windows Symbol cmap 中对应的字节可经已确认字体的编码表产生候选。嵌入 Type 1 字体可通过内置编码与 `/CharSet` 确认字形名称。原生文字和声明仍可在页数据中核对。投影记录保存源偏移和实际采用的字表或字体程序证据。不同读法按[字体绑定符号规则](math-readability.md#字体绑定符号)排序，页诊断与来源映射记录所选读法和竞争读法。同页内重复出现的字体声明、操作数字节和已验证字面共用候选。每次出现分别保留源范围，计入页内工作预算。[字体程序绑定](../../src/pdf-native-embedded-font.ts) · [PUA 阅读投影](../../src/pdf-native-pua.ts)

PDF 根 read 经 `PdfResources.ensure` 在单个原生提取任务中处理所有物理页，验证整篇产物后一次发布 `pdf-document-text-v1`。第一次请求任意 offset/limit 都先完成全文。超页数、字节、任务期限或任一页失败均结束任务并保留失败诊断。显式文本 page 独立完成所选一页，可复用完整缓存。根 journal 与复用全文的页叶引用同一份按内容寻址的 `reading.txt`。读取窗口根据行块的字节范围取出相交块并校验摘要，完整导航和导出仍可读取全文。JSON 证据的窗口保留格式化后的行号，只收集请求范围内的文本行。[PDF 文本范围](../../src/pdf-reading-artifact.ts) · [PDF 资源发布与读取](../../src/pdf-resources.ts)

PDF 文字产物先写入工作区任务输出目录下的独立暂存目录，最后发布 `manifest.json`。Windows 使用扩展长度路径创建暂存目录，以支持深层工作区。

PDF 的文本叶由 [pdf-routes.ts](../../src/pdf-routes.ts) 的路由文法确定。按 URI 首次读取或导出整篇的叶（`reading.txt`、`page-index.json`、`source-map.json`、`data.json`、`diagnostics.txt`、`diagnostics.json`、`manifest.json`）会提取全文。`pages/n/` 下的叶（`reading.txt`、`data.json`、`source-map.json`、`diagnostics.txt`）可只提取该页。页号超出文档时返回提取器的页范围错误。页图 `pages/N/image.png` 和源幻灯片图 `slides/N/image.png` 可从规范路由按需渲染。各格式的虚拟图像叶名称均为 `image.png`，实际媒体 MIME 和导出 PNG 文件由其内容与操作确定。

每页先有唯一生成的 `[page n]` 行；原始文字单独保存，source-map 区分 generated 页码与 source 页文字。`page-index.json` 保存连续页范围、markerLine 和页图导航。空提取页同样占一个物理页号；原文字面同形 marker 只在投影中转义。页号与路由来自结构化索引。

## 根视图与叶

| 对象/字段 | 含义 |
|---|---|
| `pages/n/reading.txt` | 所选物理页的完整冻结阅读叶，行号从 1 开始 |
| `pages/n/image.png`、`slides/n/image.png` | PDF 物理页图或源幻灯片图，可从规范路径按需渲染；不同渲染材料化结果可用 `renders/N/image.png` 序号路径 |
| `slides/n/figures/k/image.png` | 对应幻灯片源图片；k 为源对象从 1 开始的序号 |
| `slides/n/tables/k/grid.txt` | 对应源表格的完整管道表、单列正文或表内坐标记录；缺少页或幻灯片映射的对象使用 `body/` |
| `pages/n/source-map.json`、`pages/n/data.json` | PDF 单页的原生文字来源映射和数据；整篇另有 page-index.json 与 source-map.json |
| `sheets/sN/reading.txt` | 规范工作表正文叶 |
| `sheets/sN/ranges/A1-B2/reading.txt` | 工作表范围正文；坐标端点转为大写，单格路径为 `A1-A1` |
| `sheets/sN/grid.txt`、`sheets/sN/ranges/A1-B2/grid.txt` | 对应工作表或范围的单元格网格 |
| `sheets/sN/.../raw.json` | 对应工作表或范围的完整 IR |
| `sheets/sN/.../data.json`、`index.txt`、`diagnostics.txt`、`source-map.json` | 工作表或范围审计数据、索引、诊断与来源映射 |
| `sheets/sN/ranges/A1-B2/image.png` | 规范工作表区域图像证据；不同渲染材料化结果可用 `renders/N/image.png` 序号路径 |
| `reading.txt` | 完整选定内容的固定正文 |
| `totalLines` | 固定正文或叶的实际行数 |
| `units` | 窗口内的页、幻灯片、工作表或章节范围 |
| `window.next.file_path` | 同一叶的 URI，并保留版本路径 |
| `window.next.offset` | 下一窗口起始行，为实际最后返回行 + 1 |

后续窗口只读已完成固定文本，不触发后续页提取。任意合法 offset 从全文截取；EOF+1 允许空窗，更远报越界。`window.next` 始终使用最后实际返回行 + 1，不把 context 计入正文。

PDF 页范围转换为 `units.exact: true`，连续覆盖窗口正文。根正文使用全文行号，页叶使用页内行号。幻灯片、表和章节使用各自投影记录的跨度，`exact: false` 允许正文行位于单元范围之外。页号由源页索引决定。

全文失败保留有界失败进度与恢复入口，不将半成品登记 ready。原文件显式重读可以开始新的完整尝试；固定 URI 不把来源变化或配方变化悄悄绑定到新版。

## 搜索和大纲

`readNavigation` 与行窗口共用来源绑定、叶选择、版本选择及格式处理，提供叶的完整行序列、单元跨度、标题块起始行和告警。搜索在固定文本上对每行做 NFKC 与 Unicode 默认大小写折叠后执行字面子串匹配。跨相邻两行时，两端均为东亚文字则直接连接，否则插入一个空格。跨行命中归于第一行，每个行号最多返回一次。超过 160 个码点的命中行显示命中位置附近的片段：片段在字素边界截取，被截的一端带 `…`，行尾附 `(excerpt: chars A-B of N)` 给出片段在原行中的码点范围，因此源文本自带的省略号不会被当成截断。命中词比片段长时从命中起点显示。输出上限很紧时片段围绕命中位置继续缩短，范围标注保持准确。

大纲从单元跨度取起始行。PDF 仅列物理页，工作簿列工作表。演示文稿和电子书使用投影的 `title` 与 `section_header` 块及行首标题记号，Word 使用投影中的 `#` 标题记号。单元标记后紧跟标题时，该标题合入同一条目。没有自带标记行的单元（电子书章节）以 `[section N "标签"]` 开头：首行是与标签相同的标题时条目只显示标题，有标签而首行不是标题时条目只显示标签，没有标签时显示首行。条目中的标题或首行超过 160 个码点时按正文窗口的截断记法缩短。电子书同时使用目录和内链映射到实际正文行的目标，即使目标位于普通段落内。源结构中没有可定位正文的目标仍保存在电子书索引或章节证据。标题覆盖取决于源样式和投影保留的证据。

两种视图均保留原行号，使用字节预算及可选条目数量分页。存在后页时，`more.offset` 为最后返回条目的原行号加一。页尾给出续读或从条目读正文所需的 `offset` 与版本化文件路径，以及本次调用须保留的 page、sheet、range 选择器；按命中行号调用普通 read 可读取正文及相邻行。对已发布叶进行搜索或生成大纲可复用固定文本及结构事实。

## 投影与资源发现

演示稿正文以 `[figure slides/2/figures/1/image.png]` 标记可读图片。将标记路径接在窗口的资源根 URI 之后，即可用图像视图读取。缺少可用图片时，标记指出已知的源页号。图的来源信息保存在相邻的 `meta.json`。整篇总预算使图像或来源细节无法交付时，整篇所见的图记录保存在同路径下的 `document-meta.json`。表格公式的预览引用指向该记录时，整篇对应的网格、数据和 HTML 位于 `slides/N/tables/M/document/`；单页读取按该页预算发布 `slides/N/tables/M/`。与生成标记同形的字面幻灯片文本带前导反斜杠。

完整简单表格以 `[table 2x3]` 加管道表呈现。合并单元格、预览、结构告警或图片格所在的表格使用带 `grid.txt` 路径和对应属性的标记。相邻的 `data.json` 包含表格结构和完整单元格，`table.html` 提供 HTML 表格。完整简单表格的辅助引用依然按行归属于相应幻灯片。

指定一张幻灯片的读取和便携导出按源顺序定位 `slides/N/reading.txt`，从该幻灯片及其关联部件提取内容。页面资源的行号从 1 开始，表格和图像用本页源顺序编号。独立页的证据保存在 `slides/N/data.json`、`slides/N/source-map.json`、`slides/N/diagnostics.txt`，兼容性证据随产生的页面一起发布。整篇的同类证据保存在资源根路径。整篇和单页的 `data.json`、`source-map.json` 从冻结证据生成缩进 JSON，续读按该表示的行号定位。多页便携导出按页集合批量读取，图与表按所选内容的相对路径写入导出包。

PPT/工作簿等结构表示的 `project` 按 worker 的块顺序替换表格/图片占位，保留局部 loss，重算 JS 阅读行的 source-map。表格投影的 `TABLE_SPAN_OVERLAP_REPAIRED` 与 `TABLE_STRUCTURE_UNVERIFIED` 告警同时写入该表 grid 资源和当前阅读窗口；结构不可靠的表在正文中改用带表内行列坐标的文本网格。阅读候选携带与候选行相交的引用。展示层从最终保留的正文行选取附带资源，文件内的图像需通过图像入口读取。

长行拆分后同步重映射块、单元跨度和引用行范围，使选页与源映射对应最终显示行。工作簿从生成时只在单元格之间拆分。续行前缀与未消费的源文本分开计算；过小的行预算无法容纳完整字符或前缀时明确失败，不进入无进展循环。长度准入只针对“整行就是一条资源引用”的行（可选 `[continued] ` 前缀 + 一个方括号标签 + 一个 `docio://` URI）；其它含 URI 的超长行按普通行折行，若折行使某个 URI 不再完整，则投影追加 `PROVENANCE_WRAPPED` 告警并给出受影响数量，不使整个投影失败。

展示层用相同的包裹结构计算和渲染窗口。未给出 `limit` 时，正文使用 `documentReadBytes` 的目标字节数，并在可用范围内对齐单元边界。整个渲染结果受 `readMaxBytes` 约束，超长首行可带截断提示输出。展示层按阅读影响与严重程度选取注记，区分省略的注记数和诊断数，并选取相关资源与上下文，并根据最终保留的正文行重算单元跨度和续读位置。

窗口以 `N: text` 呈现正文，控制字符以可见转义显示。PDF 页上没有可用 Unicode 值的字符（控制码、非字符、替换字符）是定位到页的读者提示：窗口包含该页时显示受影响的字符数和核对页图所需的 `view="image", page=N`，例如 `(Note: 4 characters have no usable Unicode value in the PDF text and appear as \uXXXX; verify the page image - view="image", page=6.)`；只含方向控制符的页不产生读者提示。`&`、`<`、`>` 等保留原字符。HTML 与 Markdown 导出分别按其语法转义，Text 与 JSON 导出保留相应文本和结构。幻灯片选择使用块索引中的页号和行范围，表格与图片资源映射使用解析器对象引用。

实际资源包括 PDF 原生页文本/原始数据/页索引/逐页诊断、slide 选择、worksheet/range grid、单格 JSON、表 IR/HTML、图元数据、embedded asset、渲染 recipe、初始 index/diagnostics 和固定表示下的 source-map/IR。PDF 中有依据的 PUA 解码只进入阅读投影，原始数据保留源码位，映射证据与未解码数量分别保留在 source-map 和诊断中。JSON sidecar 读取以格式化的行投影提供窗口；原始产物仍以固定字节保存。路由按资源位置和类型命名；白名单中存在某路由不等于已经登记，更不等于所有文档都能生成它。

工作簿挂载保存工作簿目录，单张工作表和范围正文按需从冻结记录生成。原生工作表正文叶为 `sheets/sN/reading.txt`，范围正文叶为 `sheets/sN/ranges/A1-B2/reading.txt`；两者的紧凑单元格记录叶使用相应的 `grid.txt`。`sN` 是源工作表顺序号，范围端点大写，单格规范为 `A1-A1`。对应的 `raw.json` 提供当前工作表或范围的完整 IR；`data.json` 保留工作表/范围审计视图，并与 `index.txt`、`diagnostics.txt` 和 `source-map.json` 一起保留结构及来源证据。工作表与范围详情和单元格 JSON 仍按需从冻结记录生成。含公式的 XLSX 在正文图例中提供当前叶的重算链接，该链接使用所选叶对应的 `recalculated/` 路径。重算只在显式读取该路径时启动；导出使用已发布的重算结果。区间及单格详情继续使用源坐标。已经发布的重算资源可直接按行续读。

原生阅读配方中，DOC/DOCX 使用 `word-source-graph-v36`，PDF 使用 `pdf-document-text-v5`，PPT/PPTX 使用 `presentation-node-v10`，XLS/XLSX 使用 `workbook-node-v4`，电子书使用 `ebook-reading-v20`。配方参与阅读文本、告警、引用、单元及语义资源路径的绑定。

DOCX 不虚构物理页号；PPTX 的 slide 叶筛选自身正文、引用及 IR records，不携带整套演示文稿的表格。工作簿子资源限定具体 sheet/range。大表预览与完整表资源来自同一 IR，不通过“缓存更热”改写已发布行。

长 JSON 字段的 read 可以是有界虚拟行片段；需要完整合法对象时导出 JSON，不能把含 `[continued]` 的文本片段拼接后视为原始 JSON。

Word 保留实际 TAB；生成标记、URI 和证据 JSON/XML 行保持完整。纯图片来源的正文带无源文字告警，`layout/index.txt` 同时列出页图和 `layout/pages/N/reading.txt`。后者读取布局 PDF 页的可提取文字，明确标记其派生来源和映射限制；解析失败返回错误码、原因、源页和可读取的页图入口。`layout/recovery.txt` 返回已记录的布局失败、已有对象预览和原件导出操作，本身不重试 Office。

## 阅读边界

PDF 原生页文本保留抽取顺序及物理页映射。全书版面、表格和公式关系需要通过页图查看。

别名刷新、嵌入文档和来源证据的回归用例见 [alias-revisions.test.js](../../test/alias-revisions.test.js)。窗口、告警与来源单元用例见 [resources-v4.test.js](../../test/resources-v4.test.js)、[core-facts.test.js](../../test/core-facts.test.js)。锁、缓存和字节校验见 [存储模块](storage-and-lifecycle.md)。

大纲采用来源块的标题标识、单元边界和电子书目录地标。搜索和大纲扫描在行批次之间让出事件循环，并检查宿主的取消信号与总时限。

从文档表格中途续读时，候选窗口按表格块的实际行范围取回起始行。含标记的管道表同时提供表头。上下文保留原行号，并与正文共同受窗口的字节上限约束。

演示稿的全文和单页结构使用相同的页内对象标识。表格公式的来源可在相应的 `data.json` 和 `source-map.json` 中定位。当行宽不足以容纳完整图片或表格标记时，正文使用短标记，并在该行的关联资源中保留路径。没有可用图像的每个源位置分别保存原因。
