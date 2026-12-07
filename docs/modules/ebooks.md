# 电子书阅读

| 职责 | 主要源码 | 代表测试 |
| --- | --- | --- |
| 格式探测、线程调度与 Worker 入口 | [ebook-format.ts](../../src/ebook-format.ts)、[ebook-reader.ts](../../src/ebook-reader.ts)、[ebook-worker.ts](../../src/ebook-worker.ts)、[ebook-worker-failure.ts](../../src/ebook-worker-failure.ts)、[node-document-jobs.ts](../../src/node-document-jobs.ts) | [ebook-service.test.js](../../test/ebook-service.test.js)、[ebook-worker-failure.test.js](../../test/ebook-worker-failure.test.js) |
| EPUB / MOBI / KF8 结构解析与样式 | [ebook-parser.ts](../../src/ebook-parser.ts)、[ebook-archive.ts](../../src/ebook-archive.ts)、[ebook-xml.ts](../../src/ebook-xml.ts)、[ebook-mobi.ts](../../src/ebook-mobi.ts)、[ebook-kf8-text.ts](../../src/ebook-kf8-text.ts)、[ebook-styles.ts](../../src/ebook-styles.ts)、[ebook-reading.ts](../../src/ebook-reading.ts) | [ebook-parser.test.js](../../test/ebook-parser.test.js)、[ebook-reading-quality.test.js](../../test/ebook-reading-quality.test.js)、[ebook-mobi-real.test.js](../../test/ebook-mobi-real.test.js) |
| 图片、字体、CSS 与媒体资产 | [ebook-images.ts](../../src/ebook-images.ts)、[ebook-image-source.ts](../../src/ebook-image-source.ts)、[ebook-image-cache.ts](../../src/ebook-image-cache.ts)、[ebook-assets.ts](../../src/ebook-assets.ts)、[ebook-package.ts](../../src/ebook-package.ts)、[ebook-fonts.ts](../../src/ebook-fonts.ts)、[ebook-css-resources.ts](../../src/ebook-css-resources.ts)、[ebook-kindle-resources.ts](../../src/ebook-kindle-resources.ts)、[ebook-media.ts](../../src/ebook-media.ts) | [ebook-images.test.js](../../test/ebook-images.test.js)、[ebook-fonts.test.js](../../test/ebook-fonts.test.js)、[ebook-css-resources.test.js](../../test/ebook-css-resources.test.js)、[ebook-media.test.js](../../test/ebook-media.test.js) |
| 投影、分块证据与离线 HTML 导出 | [ebook-projection.ts](../../src/ebook-projection.ts)、[ebook-body-storage.ts](../../src/ebook-body-storage.ts)、[ebook-evidence.ts](../../src/ebook-evidence.ts)、[ebook-evidence-store.ts](../../src/ebook-evidence-store.ts)、[ebook-export.ts](../../src/ebook-export.ts)、[ebook-warning-policy.ts](../../src/ebook-warning-policy.ts) | [ebook-integration.test.js](../../test/ebook-integration.test.js)、[ebook-compact-evidence.test.js](../../test/ebook-compact-evidence.test.js)、[ebook-export.test.js](../../test/ebook-export.test.js) |

`DocumentService` 将电子书解析产物送入共享的 `DocumentResources.project`、表格投影与资源注册流程。

## 格式与结构

宿主按 `.epub`、`.azw3`、`.mobi` 扩展名接管 `read`/`export` 并保护原文件免受普通文本修改。来源快照的 EPUB ZIP 中央目录名称及 Palm 数据库 `BOOKMOBI`/MOBI 版本参与内容识别。未知普通 ZIP 继续原有 Office 识别路径。

EPUB 读取 `META-INF/container.xml`、OPF metadata/manifest/spine，并按 spine 顺序读取 HTML/XHTML。支持 HTML fallback；`linear="no"` 项仍按包顺序读取并告警，多 rendition 选择第一个支持的 rootfile。同 id、全部属性相同且无内容的重复 manifest 项去重并告警；属性冲突、缺少章节、无效引用与损坏结构使完整解析失败。解析线程从同一份来源字节建立一份 ZIP 条目与别名索引，文字、包资源与图片提取复用该索引。OPF 元信息保存在 `ebook-document-v1` 的 `metadata`。

MOBI6 从已验证的文本记录按源 pagebreak 分段。存在 EXTH 时通过 `@lingo-reader/mobi-parser` 的公开 `getMetadata()` 读取书籍元数据，无 EXTH 时直接读取源标题及编码。AZW3/KF8 从同一依赖的公开 `getSpine()` 获取 skeleton/fragment 位置，再由 `ebook-kf8-text.ts` 从已验证的文本记录重建章节。未压缩、PalmDOC 与 HUFF/CDIC 文本先进行有界展开和长度校验。依赖入口和本地组装代码均纳入解析 fingerprint。有 EXTH 的 MOBI6 和 KF8 将 `getToc()` 的目录标签及层级保存为导航项。MOBI6 目录项复用原始 `filepos` 解析，KF8 目录项与正文链接共用经过校验的 fid 和片段内字节偏移。

KF8 的 FDST 流范围必须从零开始、连续无重叠并精确覆盖所有解码文本。`textLength` 接受主 HTML flow 的末端或全部 flow 的末端两种声明。章节 skeleton 及每个 fragment 必须位于主 flow，按片段索引顺序组装完毕后才解码字符。`kindle:flow` 使用 FDST 中已验证的字节范围读取本书 CSS 或 SVG。`kindle:pos` 按 fid 和片段内字节 offset 查找原始目标起始标记的 aid/id/name，再连接到对应章节的阅读块。无法验证时明确保留 unresolved 原因。MOBI6 的解码总长须与声明值相等。

HTML 使用 parse5 静态处理。EPUB XHTML 先按有界、识别引号及注释的标记扫描展开非 HTML void 元素的自闭合写法，使自闭合 `script` 等元素保有 XML 的闭合边界；内部实体声明被拒绝。标题、段落、有序/无序列表、上下标、预格式文字、表格单元格及跨度形成阅读块。列表项的首段携带序号或项目符号，后续段落对齐首段正文。显式 `br` 保留行界，源文件排版换行归为空格。`pre` 保留原有空白，并在正文中以 `[code]` 和 `[/code]` 标明边界。表格交共享 `projectTable` 生成完整资源。嵌套表格分别保留 TableIR 与阅读块，父单元格原位置以 `[Nested table n]` 引用内表，`contentParts` 按原序保存文字和内表 self_ref，避免把源字面的同名文字误当引用；父表 `nestedTables` 与子表 `parentTable` 记录父格坐标和双向关联。内表锚点、图片及 caption 绑定自身阅读位置，嵌套结构共享整本表格对象、深度与单元格预算。章节按源顺序保存锚点、链接与公式源；内容锚点和链接记录 `blockId`，一般容器锚点使用首个内容块，表格锚点使用表格标记块，caption 及其中链接使用独立标题块。空锚点以 `position.kind=before/after` 记录相邻阅读块边界，整节无内容时记录 `section`；略去的活动内容记录 `omitted`。内部链接按来源路径和 fragment 解析到 `target.section/blockId/position`，缺失目标保留 unresolved 原因。OPF 指定或 manifest 声明的 NCX，以及无 NCX 时 EPUB3 的 toc nav，保存有序导航文字、深度、来源和目标。`source-map.json` 的位置为 `{section, href, coordinateSpace:"ebook-spine"}`，不声明物理页或原字符串逐字符映射。

章节的 HTML 结构校验同时建立节点的源顺序索引，供样式记录、锚点和阅读位置绑定复用。相邻阅读块边界只为尚未绑定阅读块的引用记录。

表格的 `<th>` 及其有效 `scope` 保存在单元格数据和表格 HTML 中。首行完整声明列标题的简单多列表格显示为 Markdown。纯数据多列表格以及含混合标题、行标题或合并跨度的表格使用表内行列坐标，坐标上的 `[th]` 或 `[th:row]` 等标记保留标题角色及作用域。纯数据单列表格可按行显示。

图片及媒体在正文和表格中按来源顺序标明出现序号。图片以 `[image 1 "替代文字"]` 或 `[image 1]` 投影。位于连续文字中、CSS 声明以 em 计的字高尺寸及垂直对齐的图片使用 `[inline image 1]`。音视频以 `[media 2 "替代文字"]` 或 `[media 2]` 投影。引号中的值经过 JSON 字符串转义，正文替代文字最多 160 个码点，完整替代文字、源引用及所属阅读块保存在图片数据中。章节标题元信息和链接标签使用普通替代文字。`body/figures/<n>/image.png` 选择该序号的图片。模型查看按实际媒体类型提交图片，PNG 导出使用 PNG 文件。同一图像的原始及规范化字节按内容去重。音视频的正文标记表示静态出现，验证通过的包内媒体由离线 HTML 导出保留。

`span` 以开头连续图片的明确「側批／夾批／眉批／回前批／回後批」alt 标签建立批语范围，EPUB footnote/endnote/annotation 语义也建立注释范围。正文中的内联批语和脚注使用 `[note: 内容]`，含独立段落、换行或表格的注释使用独立的 `[note]` 和 `[/note]` 边界。章节标题元信息剥离明确注释范围。注释正文中的图片标记仍保留自身序号。`epub:type="noteref"` 或 `role="doc-noteref"` 的链接，以及同章节中明确指向 `duokan-footnote-item` 的 `duokan-footnote` 链接，使用 `[noteref: 内容]`。已解析的目标通过关联资源给出章节阅读 URI 和行号。相邻小字根据字号证据独立投影，批语归属取自明确的语义标记。

Ruby 以 `基字(读音)` 投影，逐组保存 base/readings，JSON 的 ruby source 保留 rb/rt/rp/rtc 等原始分组标记。正文和章节阅读保存注音的字符范围，搜索可以匹配展示文字、基文及读音，并返回原始展示行。简单的 HTML `i` 和 `em` 行内文字保持原有标签边界。HTML 上下标和 CSS vertical-align 的 sub/super 对应 `_{内容}` 和 `^{内容}`。小于父元素、同级有普通文字的行内小字段使用 `[small: 内容]`。注释内、上下标内及覆盖整段的字号作为源样式证据保留，颜色和较大字号也留在源样式证据。章节的 `sourceHtml` 保存原 HTML，`stylesheets` 保存来源 CSS 和未求值规则，`styledContent` 以源树顺序号、属性、blockId 和 styleId 连接到去重的 `styles`。样式记录保存级联声明、本节点声明、来源选择器、文件、important 和继承证据。同一本书中近期访问且符合容量上限的相同 CSS 源共享解析后的规则。章节按自己的样式表顺序应用规则，并在样式证据中记录本章引用的样式表路径。静态 cascade 识别类型、class、id 复合选择器及子代和后代组合、内联声明、优先级和文本样式继承。符合源字号和对齐证据的段落可形成标题，NCX 锚点提供与之对应的深度。双侧缩进形成独立缩进块，list-style 处理继承与本节点重设。条件规则、伪选择器、导入与完整视觉布局保留源文及未求值说明。

正文折行按 Unicode 字符边界切分普通文字，纯折行产生的余行带 `[continued]`，源 `br` 仍为独立换行。生成标记保持完整，可超出优先行宽，但受独立最大行长及整本字节预算限制。可能与标题、缩进、边界及行内生成标记混淆的字面文字用反斜杠区分。MathML 保持正文中的公式范围，原始片段及结构未验证告警随章节证据保存。

Kindle 已验证的 `aid` 选择器通过对应源元素的阅读块或相邻 `position` 边界建立目标。无文字的章节锚点、分页元素与末尾元素保存 `before/after/section` 位置；同元素上的 `id/name` 锚点可提供相同边界证据。

MOBI6 的 `a[filepos]` 以解压记录流的原始字节位置解析，UTF-8 目标必须落在完整字符边界。流首的 BOM 计入源字节位置。按 pagebreak 分段后，`linkTargets.sourceOffset` 保存章节内原字符串偏移，`sourcePositions` 以 parse5 源位置连接实际元素或文字节点及其阅读块。缺失、越界、编码中断或没有可对应源节点的位置保留 unresolved 原因。`sourceHtml` 保留原文，派生浏览器锚点仅在导出 DOM 插入。原目标有 id 时沿用原 id，文字内部目标在对应解码字符边界插入空 span。

空标题元素和仅含空白的标题样式段落保留来源边界，不生成只有标题标记的阅读块。`ebook-kindle-resources.ts` 为 CSS 引用的 Kindle FONT 记录验证资源区间、XOR 密钥、zlib 校验和、展开上限、声明长度及字体表边界，输出解码字体、原记录与解码字节的 SHA-256 及清单。

## 阅读与资源

EPUB 原 spine 项按包顺序保留，`spineOrdinal` 保存原序号。解析器仅追加正文链接或已读取导航实际指向、同时在 manifest 与 ZIP 中存在的 HTML，再跟随追加 HTML 的实际链接；路径去重避免循环，未链接 manifest 项不进入阅读。追加项的 `supplemental=true`、`linkedFrom` 和 `ebook-linked-resource` 坐标说明其来源关系，不声明原 spine 序号；`order` 仅为当前阅读资源索引。整组章节共享条目、XML、深度、文本及产物预算。校验器同时核对原 spine 顺序、补充来源链接、节 href 及坐标空间。

解析器序列化配方为 `ebook-reading-v6`。根阅读先完成整本选定结构，再发布表示标识为 `ebook-reading-v6` 的根阅读和 `offset`/`limit` 窗口，存储配方为 `ebook-reading-v20`（`EBOOK_TEXT_BINDING_VERSION`）。`readLimit` 仅约束单次窗口，整本受字节预算约束。来源变化后，旧资源续读按共享机制失效。公开 `data.json` 保存 `ebook-document-v1`，诊断保存在 `diagnostics.txt`。`index.txt` 按来源顺序和层级呈现目录，已解析的条目包括目标 `sections/<n>/reading.txt` URI 及章节内行号。章节清单另列可用的章节阅读 URI。章节 `meta.json` 保留 HTML、CSS、ruby、锚点与样式证据，内部链接的 `reading` 指定资源 URI 与章节内 offset。补充 HTML 在目录和章节选择描述中标记为 linked resource。无阅读块的章节仍发布来源证据和明确的空投影说明。

较长的正文按行写入带 SHA-256 摘要的文本块，章节只登记它在这些块中的起点与行数。正文窗口只载入覆盖所选行和表头上下文的块，检索和整篇文本导出可重建完整行序。完整块定位在 `source-map.json` 中，阅读叶只保留标题和表格边界。

投影按章节建立阅读块、正文、图片、表格与引用范围索引。根阅读为有正文的 spine 章节保存行范围、与 `sections/<n>` 一致的章节序号及标题，`total` 为 spine 章节数。有正文的 spine 章节叶有一个单元。引用绑定到携带它的阅读块的行。图片按出现序号发布可读地址并把相同内容绑定到同一份图像字节，正文图片编号对应的引用标为 `inline`。正文图片提取失败按章节记录 `EBOOK_IMAGE_UNAVAILABLE`，音视频占位按章节记录 `EBOOK_MEDIA_STATIC_PLACEHOLDER`。CSS 图像声明随样式与图片证据保存，缺失的 CSS 图片引用记为 `EBOOK_STYLESHEET_IMAGE_UNAVAILABLE`。正文视觉对象计数涵盖正文和媒体预览引用。内部链接保存在章节证据，目录项通过目录与大纲访问。大纲的地标来自导航文档的条目，以及目录式章节里的正文链接：一个章节的内部链接文字占该章节文字（去掉空白后）至少 20%（`CONTENTS_LINK_SHARE`）时，它的链接目标以链接文字为标签进入大纲；正文明示的注释引用也发布可跟读的目标，返回链接与交叉引用保存在章节的链接证据。

解析器把 `EBOOK_EMPTY_SECTION`、`EBOOK_ACTIVE_CONTENT_OMITTED`、`EBOOK_FORMULA_UNVERIFIED`、`EBOOK_CONTROL_CHARACTERS_REMOVED` 记录在产生它的章节上（`issueCodes`），被省略的活动元素种类计入 `omittedElements`。根阅读按 `sections/<n>` 保存来源告警，spine 章节事实带单元，补充章节事实带可用的正文行范围。重复的纯脚本省略在根阅读合并为一个带影响章节数的信息事实，各章节证据保存自身的元素计数。`EBOOK_ACTIVE_CONTENT_OMITTED` 的 `params` 给出对应章节的元素种类及是否仅为 script。章节叶的已知损失取自本章节的告警；其他章节的告警保留自身的来源及单元（适用时）。导出对同一 code 与消息的告警只列一次。

完整电子书的根阅读来自已发布 `reading.txt`，journal 保存完成计数。

`ebook-images.ts` 提取 EPUB 图片、内联 SVG、Kindle 资源记录与本书 SVG flow。`original-image.ts` 从受支持栅格的原始容器读取媒体类型、尺寸、帧数与方向，并校验字节与像素预算。清单保存原始字节与 SHA-256、原始媒体类型、尺寸、出现位置和失败原因。模型查看在宿主接受源类型与容量时提交源 PNG、JPEG、WebP 或 GIF。需转换的图片与 PNG 导出按需调用 Sharp，转换应用 EXIF 方向并对动画取首帧。SVG 的本包栅格依赖在转换前验证并内嵌。图像文件按内容去重，正文每次出现有独立来源范围。`ebook-assets.ts` 在主线程按文件验证清单、哈希、长度与支持直传的栅格属性。`ebook-package.ts` 保留 EPUB 包内 CSS 与字体文件，资源 href 同时保留 ZIP 名称和经验证的名称别名。

图片注册配方在挂载内复用 `source.bin` 中的 EPUB 成员和 MOBI/AZW3 原始记录，SVG 的本包图像依赖也使用这些区间。预览在校验已授权来源的身份与摘要后，从快照读取配方指向的区间。EPUB 压缩成员按原始长度有界解压并校验 CRC，所有图像输入再校验 SHA-256，包括已有 PNG 缓存的读取。用于补齐四字节边界的 GIF 尾部零字节随原始记录保留。独有的 data URI、内联 SVG 和解压后的 Kindle SVG flow 等图像字节存为内容寻址文件。HTML 导出从有界的解析产物保留可用的原始栅格图。

`ebook-fonts.ts` 为 EPUB IDPF 与 Adobe 字体声明执行有界解混淆。IDPF 密钥取 OPF `unique-identifier` 指向的 identifier 原文，去除 XML 定义的四种空白后生成 SHA-1，对前 1040 字节逐字节循环 XOR；Adobe 取 OPF 中首个 UUID URN 的 16 字节大端表示，对前 1024 字节循环 XOR。解码结果通过共享 [font-sfnt.ts](../../src/font-sfnt.ts) 检查 SFNT/TTC/WOFF/WOFF2 头、表目录范围及 `families`/`fsType`/`embeddingPermission` 元数据；原始混淆字节和解码字节分别保留 SHA-256、长度与文件路径，离线资源映射指向解码字体。解码失败保留原字节与逐项原因，不发布混淆字节为可用字体。两种表示均纳入产物预算；字体表校验不等同于浏览器排版验证，不修复源字体表或补全缺失字形。

正文 read 的顶层质量、sourceAccounting 与相同正文的 export 质量使用相同已知损失状态。图片延迟信息说明图像通过独立资源读取，保存可用预览数量；实际失败的图片保留逐项原因。来源映射或诊断资源自身的质量描述只针对所选元数据资源。

本机 EPUB、AZW3 和 MOBI 来源由 Node 服务读取。资源 URI 从注册表恢复已识别的格式。

原书 `page` 和整书 PNG 导出被拒绝；图片 URI 支持 `view="image"` 和 PNG 导出。文字、Markdown、HTML、JSON 导出使用共享 bundle；已注册表格资源可导出 CSV/TSV。`ebook-export.ts` 为每章生成独立 HTML，保留源 DOM、ruby、竖排与 CSS 原位置，`index.html` 按源目录层级生成嵌套列表，验证过的目标与正文内部链接连接本地章节锚点。本包 CSS import、字体与图片改写为包内资源。原始栅格图在浏览器支持时直接复制，SVG 或需转换的类型使用已验证 PNG。脚本、事件、网络加载与主动嵌入受清理及 CSP 限制；`export-manifest.json` 记录源章节哈希、资源缺失及清理说明。

HTML 导出把 Kindle embed/flow URI 作为书内资源键匹配字体、CSS 背景及图像依赖。内联 SVG 保留向量结构并复制原始栅格依赖；实际图像元素或 CSS 引用的独立 SVG/TIFF 等非浏览器栅格资产在导出时有界生成 PNG。资源 URL 的原始 ASCII 边界空白先移除，再解码路径；已解析的包内路径直接作为键，保留字面百分号文件名与空格文件名的区别。图片匹配包括章节、资源基址和原引用，规范化缓存身份包含 SVG 依赖哈希。相同导出告警按来源、代码和说明去重，保留受影响章节集合。

`ebook-media.ts` 检查 OPF 声明的 MP3、MP4/M4A、Ogg、WebM、WAV 资源容器头。有效音视频以原始字节、SHA-256 和字节数保留，HTML 使用本包媒体及原生 controls，移除 autoplay 并设置 preload=none；浏览器是否能够解码具体编码仍取决于其能力。无效媒体仅保留原证据与逐项诊断。视频 poster 进入独立图片资源。静态文字阅读保留媒体占位，不生成音视频转录。

## 执行与容量

根 `data.json`、`source-map.json` 和 `body/tables/<n>/data.json` 按完整行分批编码缩进 JSON，单批最多 16 Ki 个 UTF-16 码元，更长的行分段编码。UTF-8 字节切分为 128 KiB 证据块，独立压缩后合并写入不超过 2 MiB 的内容寻址文件。单份证据并发写入的文件合计不超过 2 MiB。索引保存每块在文件内的偏移、长度与 SHA-256。JSON 阅读按已冻结的行宽建立稀疏检查点，只读取相交的块并分别校验和解压，到达行数或输出字节上限即停止。章节 `meta.json` 从根数据的对应字节范围投影，章节阅读的 JSON 导出从相同证据中组合元数据、源章节和相关正文、表格、图片及链接目标。JSON 导出使用完整的紧凑 JSON。紧凑证据装配和 JSON 证据的整叶文本导出受当前导出字节预算约束。

注册表为电子书图片发布独立的内容寻址绑定索引，`registry.json` 固定其哈希指针；索引连接同次注册的主 payload、来源与后端身份、别名以及各图片 recipe 的哈希文件；同一图片的各次出现共用一个 recipe，其文件保存一次。图片 bind/resolve 校验来源快照和选定绑定，不装载正文 journal 或全部章节字典。

同一绑定索引的 `texts` 保存各文本资源的 payload 指针及批次内选择键。`ResourcePayloads.save` 在序列化主状态的同一遍历中收集这些指针，主状态与索引引用相同的内容寻址节点。小文本共享有界批次，读取时校验整批字节摘要后仅解码选中成员，不展开同批次中其他资源的引用。文字续读和 URI 解析仅装载选定文本，强制验证其资源摘要；已有阅读的电子书按原路径读取、检索或取大纲时，`findOrCreate` 同样只装载根阅读叶。导出及写入仍装载完整状态。未发布文本时使用完整绑定完成首次解析。存储配方参与来源注册键与续读身份校验。

已登记别名的电子书按原路径再次读取或导出时，绑定确认别名记录、身份和 mount 均匹配，并复验来源后复用既有登记；该路径不取别名锁，也不重写完整注册表。需要首次分配或重新绑定的别名仍走完整发布流程。

需要 PNG 转换时，`ebook-image-cache.ts` 保存转换结果。缓存键由图片配方摘要、来源 SHA-256 和已发布后端身份组成。PNG 与结果记录均内容寻址，小型结果指针通过临时文件与硬链接原子发布。图片读取校验原图及依赖，PNG 读取也检查缓存文件的哈希和尺寸。生成与发布期间再次校验后端身份和来源快照，取消或来源变化会终止结果指针的发布。

每个 workspace 服务的 `ebookJobs`（`NodeDocumentJobs`）只运行一个电子书线程，等待队列受 `maxQueuedJobs` 约束。等待取消移除任务；活动线程取消/超时后，等待 `terminate()` 与私有目录清理完成才启动下一项。整本解析与单图规范化线程的 V8 old heap 上限均由 `resolveWorkerHeapMb(config, 'default' | 'image')` 计算：`workerMemoryLimitMb` 为正整数时直接使用该值，为 0 时按 `maxArtifactBytes` / `maxImageBytes` 自动推导；young heap 为 32 MiB，栈为 4 MiB。这些不是进程 RSS 或原生 Buffer 内存的系统硬限制。

ZIP 检查条目数、路径、局部/中央目录原始名称字节一致性、压缩方式和展开预算。`readEbookZipEntry` 以原生 zlib 展开 deflate 条目，输出以条目声明的大小为上限，展开结果的长度和 CRC-32 与声明值核对；stored 条目直接取其字节区间并作同样核对。UTF-8 标志要求严格 UTF-8；无标志名称采用标准 CP437 或 CRC 验证通过的 Unicode Path extra field，未声明 UTF-8 和 GB18030 的可逆解码只建立候选别名，由包内 Unicode 引用选择；不同条目的名称或候选别名冲突被拒绝。`ebook-xml.ts` 将 metadata 序言中的单个外部或裸 DOCTYPE 替换为保留行位置的空白，不获取声明的外部资源；内部 subset、ENTITY 声明、重复或根元素后的 DOCTYPE 被拒绝。XML 另有深度、字节和对象限制；正文与表格另有结构/单元格预算，产物集合由 `maxArtifactBytes` 约束。MOBI 先检查记录区间、编码、加密和声明长度；压缩文本预检限制实际展开、字典递归、循环和缓存量。声明为 UTF-8 的文本按记录顺序流式校验，跨记录的字符按完整序列判定；MOBI6 把各记录连接成一份字节序列供 `filepos` 定位和分段，KF8 的章节与 flow 直接从记录读取。`parseTimeoutMs` 和宿主总期限在主线程生效。

DRM、ZIP 加密及加密正文返回 `DOCUMENT_ENCRYPTED`。EPUB 字体混淆逐个 `EncryptedData` 配对算法与资源引用，仅接受 IDPF/Adobe 算法且目标为 manifest 字体的情况；声明、IDPF 唯一标识符和 Adobe UUID 保存在包元数据，解码结果记录在字体资源清单。文字投影使用源 Unicode 正文。解析器不执行脚本、不获取外链、不读取书内路径指向的本机文件。

## 表示边界与依赖

静态正文显示有证据的层次、缩进和行内样式边界，离线 HTML 保留浏览器可解释的源 CSS 与字体；宿主字体环境仍会影响实际字形和排版。链接与脚注目标记录解析状态与阅读块或相邻边界。MathML 保存源标记并生成标为未验证的数学文字，不能据此声明数学或视觉无损。表格单元格文字与独立的嵌套表格资源通过有序内容片段关联。显式换行保存在单元格原文中。图像、注释、上下标等生成标记在原文中保存 UTF-16 区间，长格预览在标记边界截断。图像引用绑定到所在单元格的输出行。该行的长格预览省略图像时，相关资源列出可用图像；表格数据叶的 `pictureResources` 按出现序号保存资源 URI。MOBI6 的 pagebreak 分段不等同于语义章节；空分段允许存在。ZIP64、多卷 ZIP、未支持的 MOBI 编码/结构会明确失败。

JavaScript 依赖声明兼容范围，锁文件记录实际安装版本。生产包单独构建 `ebook-worker.js`，依赖保持 external。运行身份包含依赖实际 ESM 实现、worker 实现与容量和投影配置。并发身份检查共享一次在途计算。发布时将已绑定的身份交给解析入口，解析入口在启动线程前复查已安装的实现。电子书的读取与投影在 Node 中完成。
