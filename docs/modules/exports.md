# 导出与文件提交

| 职责 | 主要源码 | 代表测试 |
| --- | --- | --- |
| 便携导出编排、文本/表格/幻灯片/Word/电子书组装 | [portable-export.ts](../../src/portable-export.ts)、[portable-text.ts](../../src/portable-text.ts)、[export-options.ts](../../src/export-options.ts)、[pptx-export.ts](../../src/pptx-export.ts)、[word-export.ts](../../src/word-export.ts)、[ebook-export.ts](../../src/ebook-export.ts) | [export-service.test.js](../../test/export-service.test.js)、[ebook-export.test.js](../../test/ebook-export.test.js) |
| 宿主 `export` 工具、排他文件提交与输出展示 | [host/export-tool.ts](../../src/host/export-tool.ts)、[host/export-files.ts](../../src/host/export-files.ts)、[host/binary-publication.ts](../../src/host/binary-publication.ts)、[presentation/export.ts](../../src/presentation/export.ts) | [export-publication.test.js](../../test/export-publication.test.js)、[adapter.test.js](../../test/adapter.test.js) |

## 公开选择和格式

必填参数为 `file_path` 和 `format`，可选参数为 `output_dir`、`pages`、`sheet`、`range` 和 `include_assets`。原文件路径可直接导出。docio 叶已经选定内容，与页或工作表选择器互斥。普通 mount 选择当前版本；`versions/N/` 路径选择已登记的历史版本。

| 格式 | 当前输出含义 |
|---|---|
| `text` | 完整选定 reading body，不含宿主 envelope、展示行号和 Next；保留正文内资源链接 |
| `markdown/html` | 从相同 IR 展开完整表格，按策略复制资产；HTML 保留 span，源文本转义 |
| `json` | Word 阅读选择为含 `text/blocks` 的 `word-reading-v1`；显式 JSON 叶保留所选对象；其他来源为原生提取 IR，PDF 为 `pdf-native-text-v1`，pages 中的 text 为不含生成 marker 的原始提取字符串 |
| `csv/tsv` | 唯一 table/sheet/range 的值与 `semantics.json`，不重算 |
| `png` | 指定页、图像叶或已验证 worksheet range 的图像字节 |

工作簿的 HTML 和 Markdown 按冻结工作表生成完整的结构表，共用单元格值、公式缓存/重算结果、超链接与批注提取逻辑（`worksheetCellPortable`）。HTML 输出带 `data-cell`、`data-formula`、跨行跨列和每表 `<aside class="sheet-comments">` 的表格；Markdown 对无合并且不超过 256 列的工作表输出管道表，含合并区域或超宽的工作表使用 HTML `<table>`，空表标注 `*(empty sheet)*`，单元格批注附于各表 `### Comments` 小节。CSV/TSV 接受一张表或一个选区，保留保存值、来源公式和 `semantics.json`，合并覆盖位置为空。单格及区域 JSON 按工作表序号和坐标从冻结 IR 解析。顶层别名刷新后的首次详情导出可读取当前工作簿目录，并提取所选坐标的记录。

非 Word 格式的 `source` 导出（包括 PDF、演示稿、工作簿和电子书）统一以 `INVALID_ARGUMENT` 拒绝，说明仅 Word 资源支持 `source` 导出。演示稿和电子书的 Markdown/HTML 导出通过 `portable-text.ts` 保留数学公式片段、上下标标签、引用块和管道表 `<br>` 换行，并对导出图片按引用行位置内联替换对应标记；表格叶在无合并且无嵌套表时输出 Markdown 管道表。演示稿中与表格单元格关联的公式预览随资产导出，表格数据保留各单元格对应的预览文件路径。

PDF 根 Text/Markdown/HTML/JSON 导出先完整提取并校验全部物理页；显式 pages 只完成所选页集合并明确 selection。Text 保留生成的 `[page n]`，Markdown 使用安全文字围栏，HTML 使用转义 `<pre>`；reading.txt、page-index.json 和 source-map.json 区分原始文字与 generated marker。页记录携带已绑定的逻辑文字声明和源范围。选页导出保留原物理页号和页内声明编号。PDF 原生文字没有可用结构表供 CSV/TSV 猜造表格。PDF/PPT 可用 pages 选择；DOCX/工作簿没有可靠原生页文本映射。PNG 文档必须显式 pages（如 `1,3-5` 或 `all`）；图片叶/区域图不能再混 pages。

PNG 的 `pages` 对 PDF 指物理页，对 Word 指布局页，对演示稿指包含隐藏幻灯片的源顺序，对工作簿指打印 PDF 页。`maxDocumentPages` 限制一次导出的页数。整份文档超限时，可用页号或页段单独导出。导出逐张累计图像字节，达到总字节上限后无法再加入下一张图。工作簿的精确 `sheet` 与 `range` 可另选保存网格，范围内的隐藏内容可见。图像叶按部署的图像预算保存，附件服务按当前会话的限制处理交付给模型的副本。[图片与 Office 路径](images-and-office.md)

`include_assets` 用于 Text/Markdown/HTML/JSON。PDF 默认 false，显式 true 将选中页的 PDFium 图像作为 page-image 附属证据，图像提取与全文文字独立，不称为 figure 识别。Word 的 Text/Markdown/HTML 默认 true，JSON 默认 false；其他来源的 Text/JSON 默认 false。`assets.json` 记录源 URI、相对文件名和失败原因。Word 预览保留在源位置，正文引用替换为包内图片及 `evidence/` 证据文件；失败的图片引用指向可读诊断文件，错误同时进入正文、alerts 和 issues。关闭资产复制时，正文明确提示图片仍依赖原 DSH 来源。

演示稿随正文复制的图片沿用对应资源的 PNG、JPEG、GIF 或 WebP 字节及扩展名。对指定图片资源执行 `format=png` 时，JPEG、GIF、WebP、动画 PNG 或需要应用 EXIF 朝向的 PNG 按需生成单帧 PNG，裁剪图沿用已经生成的 PNG。演示稿和电子书的结构化便携投影在原表格块位置输出完整表格，绑定的图像和表格诊断继续随正文或资产提供。

演示稿显式选一张幻灯片时复用对应页叶，`pages="all"` 复用整篇冻结阅读。多张显式页由同一个 OPC 解析请求按源序读取，衍生缓存按页集合区分。该组页的投影使用所选内容共享的总图片和产物预算。独立页叶及其来源证据在单页读取或导出时按该页预算发布。选页 JSON 使用 `selected-slide-records`，每张幻灯片保留源页号与对象来源。便携导出按已绑定的嵌入图片字节生成资产，经内容摘要验证后写入 bundle。

Word 相同字节的预览只写一份图片，`assets.json` 为每个来源 URI 保留独立条目，允许多个条目引用同一文件。嵌入载荷先校验声明的字节数与 SHA-256，再按摘要共享 binary 文件；`embedded-sources.json` 保留每个对象的来源身份、part 与复制结果。导出文件的内部 `encoding` 区分 `binary` 与 `utf8`；宿主直接写入 binary 字节，文本文件使用严格 UTF-8 解码。

Word 各格式均有 `issues.json` 和 `coverage.json`。源文件路径可直接执行 `source` 导出；原件按字节保存，`source.xml` 为重序列化子树。PNG 以第一张图片为 `main`，selection 记录实际图像路径；渲染审计的对象到页映射为 unknown。普通 JSON 主文件不重复内嵌源 XML。`source-map.json` 为 `word-source-map-v2`，来源定位集中在 `sources`，`spans` 使用 `spanColumns` 声明的列序引用来源索引，同源连续区间合并。局部导出保留自身范围的来源与问题。

本地引用通过 `prepareWordPortableExport` 复用单次语义投影，在渲染阶段按本地路径回调生成正文、HTML/Markdown 和 `source-map.json`；`Resources:` 附录按来源路由保留每处出现位置，即使多处预览共享同一去重图片文件。映射的 `textFile/textField` 指明坐标载体；HTML/Markdown 随包附 `reading.txt`，普通 JSON 映射其 `text` 字段，字符偏移以该文本的 Unicode scalar 计数。XML 证据文件只含 XML 子树；证据生成失败时保留对应格式的诊断内容和显式告警。

嵌入公式的部分转换和不可解释对象在正文原位显示原因、字节偏移及源 part，保存的预览随后显示。DOCX 与归一化包的对象 `embeddedSources` 以 `encoding=package-part` 记录来源包摘要、part、字节数和对象摘要，原字节留在已存的包内；原始 DOC 盘点中的载荷使用 base64。Text/Markdown/HTML/JSON 导出从已存包读取或解码这些字节，核对包摘要、字节数与 SHA-256 后写为 `evidence/<对象路径>/embedded-N.bin`，相同内容只写一份；`embedded-sources.json` 记录位置、来源和校验结果。被选对象的重序列化 XML 写为 `evidence/<对象路径>/source.xml`，同目录 `data.json` 的 `sourceEvidence.relativePath` 指向它。原始 DOC 数学流超过单流/总内联证据预算时仍明确指向原始 DOC 的存储路径及摘要。字节校验或复制失败写入正文、告警和 issues，其他可读内容继续导出。

包内 JSON 中，已写入并校验的 `embeddedSources` base64 载荷以 `encoding=bundle-file` 和 `relativePath` 引用 binary 文件，其他元数据保留。复制失败、摘要不符或无本地文件的 base64 保留原值。`relativePath` 相对于 bundle 根目录；重序列化 XML 的边界由源对象元数据记录。

完整 DOC 正文导出另附 `legacy-storage-evidence.json`，保存原始 ObjectPool 的数学表示、诊断及存储身份；流原字节进入独立 binary 文件与 `embedded-sources.json`。该证据标记 `liveUsage=unverified`、`bodyMapping=unknown`，不作为正文公式追加。局部段落/对象导出不携带整份原始存储盘点；显式 legacy 资源导出只携带选定存储。

导出在所选内容版本上准备包内文件。PDF 页图和需要再次调用图像读取器的同文档资产使用该版本的 URI，已提取的演示稿图片直接按本次选择的工件摘要读取。可移植导出在同文档资产读取报告来源变更、版本不符或访问被拒时终止。PDF 导出按源映射改写生成的页图提示。启用 `include_assets` 时，Markdown 和 HTML 另提供指向包内页图的链接。

## Bundle 提交

省略目录时，在 workspace `.agents/docio/export` 分配唯一目录；显式目录必须不存在。当前 binary writer 限定已测试的 DSH LocalFileSystem；来源文件、内部 cache/resources 和符号链接越界目标不可作为覆盖对象。

1. 通过 provider 解析目标，检查 sandbox/write-intent，并排他创建目录。
2. 写入本任务的 ownership marker。二进制载荷在同目录暂存并同步，通过排他硬链接发布。它与本地文件服务的受保护创建共享文件系统的排他语义，先创建者保留目标。发布后记录文件身份，回滚时核对身份、字节并按观测版本删除。
3. 最后写 `manifest.json`。这是完成记录，不声称整个目录一次性原子可见。
4. 返回 `docio-export`，含 `bundle`、selection、representation、coverage 和 alerts。

bundle 内的文件名是以 `/` 分段的相对路径，清单的 `files[].relativePath` 和结果的 `bundle.files[].relativePath` 在各平台都使用这一形式，与导出的 HTML、Markdown 内的引用一致；写入磁盘时才换成平台路径。提交时直接使用服务给出的字节缓冲区，不再复制。`payloadBytes` 与 `files` 统计 manifest 之外的载荷；`totalBytes` 和 `fileCount` 包含 manifest，宿主文本分别显示两类大小。

必需产物失败不返回 complete。未提交时只清理仍可识别为本任务所写的文件；保留被改动/无法证明归属的内容，无法清完时报告残留。manifest 已落盘，即使后置 stat/observer 或调用者随后报错，也不能删除已提交 bundle。

`selectedProcessingComplete`、`projectionComplete`、assets 状态、semanticQuality 分别表达不同保证；完整阅读投影仍可能含图片链接或表格 preview。

## 导出结果与诊断

导出结果的 v5 值保留目标目录、文件摘要、字节数及 manifest 路径。`source.version` 标识导出所选版本；固定版号导出提供 `source.versionRoot`；普通别名导出在观察到来源字节变化后提供该字段。存在主文件时，`bundle.mainFile` 保存它的显示路径。模型文本列出目标、主文件、最多八个载荷文件路径、其余数量及 manifest 路径。导出不消费挂载上待显示的文档内容变化提示；导出期间解析的嵌套资产绑定到与来源相同的私有状态。可见损失由结构化 `notes` 的模板生成，详细诊断保存在导出记录里面。

导出参数和后端能力错误使用宿主文档错误。文件系统错误使用 provider 的 `FsErrorCode`，受限文件系统缺少策略服务时返回独立的宿主错误 `FS_SANDBOX_UNAVAILABLE`。

宿主提交 bundle 后依据原始告警的位置、影响和计数生成导出提示。清单把诊断保存为代码、消息及严重程度。
