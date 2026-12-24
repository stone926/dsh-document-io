# 电子书阅读

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 格式探测、线程调度与 Worker 入口 | [ebook-format.ts](../../src/ebook/ebook-format.ts)、[ebook-reader.ts](../../src/ebook/ebook-reader.ts)、[ebook-worker.ts](../../src/ebook-worker.ts)、[ebook-worker-failure.ts](../../src/ebook/ebook-worker-failure.ts)、[node-document-jobs.ts](../../src/node-document-jobs.ts) | [ebook-service.test.js](../../test/ebook-service.test.js)、[ebook-worker-failure.test.js](../../test/ebook-worker-failure.test.js) |
| EPUB / MOBI / KF8 结构解析与样式 | [ebook-parser.ts](../../src/ebook/ebook-parser.ts)、[ebook-archive.ts](../../src/ebook/ebook-archive.ts)、[ebook-xml.ts](../../src/ebook/ebook-xml.ts)、[ebook-mobi.ts](../../src/ebook/ebook-mobi.ts)、[ebook-kf8-text.ts](../../src/ebook/ebook-kf8-text.ts)、[ebook-styles.ts](../../src/ebook/ebook-styles.ts)、[ebook-reading.ts](../../src/ebook/ebook-reading.ts) | [ebook-parser.test.js](../../test/ebook-parser.test.js)、[ebook-reading-quality.test.js](../../test/ebook-reading-quality.test.js)、[ebook-mobi-real.test.js](../../test/ebook-mobi-real.test.js) |
| 图片、字体、CSS 与媒体资产 | [ebook-images.ts](../../src/ebook/ebook-images.ts)、[ebook-image-source.ts](../../src/ebook/ebook-image-source.ts)、[ebook-image-cache.ts](../../src/ebook/ebook-image-cache.ts)、[ebook-assets.ts](../../src/ebook/ebook-assets.ts)、[ebook-package.ts](../../src/ebook/ebook-package.ts)、[ebook-fonts.ts](../../src/ebook/ebook-fonts.ts)、[ebook-css-resources.ts](../../src/ebook/ebook-css-resources.ts)、[ebook-kindle-resources.ts](../../src/ebook/ebook-kindle-resources.ts)、[ebook-media.ts](../../src/ebook/ebook-media.ts) | [ebook-images.test.js](../../test/ebook-images.test.js)、[ebook-fonts.test.js](../../test/ebook-fonts.test.js)、[ebook-css-resources.test.js](../../test/ebook-css-resources.test.js)、[ebook-media.test.js](../../test/ebook-media.test.js) |
| 投影、分块证据与离线 HTML 导出 | [ebook-projection.ts](../../src/ebook/ebook-projection.ts)、[ebook-body-storage.ts](../../src/ebook/ebook-body-storage.ts)、[ebook-evidence.ts](../../src/ebook/ebook-evidence.ts)、[ebook-evidence-store.ts](../../src/ebook/ebook-evidence-store.ts)、[ebook-export.ts](../../src/ebook/ebook-export.ts)、[ebook-warning-policy.ts](../../src/ebook/ebook-warning-policy.ts) | [ebook-integration.test.js](../../test/ebook-integration.test.js)、[ebook-compact-evidence.test.js](../../test/ebook-compact-evidence.test.js)、[ebook-export.test.js](../../test/ebook-export.test.js) |

## 容器解析与结构投影

- 支持 `.epub`、`.azw3`、`.mobi`（无 DRM，DRM/加密内容返回 `DOCUMENT_ENCRYPTED`），解析运行在独立 Node Worker 线程（`ebook-worker.ts`，队列由 `NodeDocumentJobs` 按 `maxQueuedJobs` 调度，V8 堆上限由 `resolveWorkerHeapMb(config, 'default' | 'image')` 决定；触发 Worker V8 内存上限时返回带 `memory-exhausted` 原因的 `DOCUMENT_TOO_LARGE` 诊断）。`ebook/ebook-parser.ts` 预索引目录深度与章节/锚点/位置映射表并在每章结束时交给 `ebook/ebook-packing.ts` 压缩源码、样式、注音和字符证据，`ebook-worker.ts` 以 64 KiB 分块流式写出 `ebook.json`、`line-index.json` 与 `ebook-images.json` 并实时校验 `maxArtifactBytes`。压缩章节和阅读文字分别写入独立缓冲块，再按顺序输出到文件。资源扫描在单章压缩前收集样式表、去重的行内样式与视频封面引用。章节压缩数据存于 `ebook-sections.bin`，行索引保存压缩跨度、共享样式池以及各块的标签和末行。与单行正文一致的块直接使用 `view.txt` 中的文字，其余块在索引保存原文。宿主按章节顺序重建块标识、位置与行号，序列化证据时逐章展开源字段，展开量由 `maxUncompressedBytes` 限制。
- **章节来源**：EPUB 按 OPF spine 顺序并按需追加正文/导航实际链接的本包补充 HTML（`supplemental: true`）；MOBI6 从已验证记录按 `pagebreak` 分段并保留 `filepos`；AZW3/KF8 经 `@lingo-reader/mobi-parser` 取 spine 与目录，由 `ebook/ebook-kf8-text.ts` 从原始记录与 FDST 重建章节与 `kindle:pos`/`aid` 锚点。
- **HTML 与阅读语法**：`parse5` 静态解析（EPUB XHTML 预处理非 void 自闭合标签，剥离脚本并拒绝外部加载），投影保留标题、列表、代码块（`[code]`）、Ruby 注音（`基字(读音)`，搜索同时匹配基文与读音）、上下标（`_{…}`/`^{…}`）、局部小字（`[small: …]`）、批注/脚注（`[note: …]`/`[noteref: …]`）、数学公式、数据表与图文标记，正文保留 CJK 兼容字符与部首。EPUB 在含 PUA 的文本节点上按实际 CSS 字体、字体资源及内嵌字符映射判定读法。适用范围或读值未决时显示 `[unknown symbol]`，章节记录 `SYMBOL_PUA_UNMAPPED`。MOBI/KF8 的 CSS 若明确选用 Kindle FONT 记录，则先按记录编号和编码解出字面。MathML 标记的运算符、数值及标识符角色可为已经存在的竞争读法提供启发式线索。原 XHTML、变更位置、原字符以及已采用字体的原始与解混淆摘要保存在来源数据中。离线 HTML 导出在同一源位置重放该版读值。
- [数学阅读](../../src/ebook/ebook-mathml.ts)按 MathML 的结构读取 `semantics` 主分支，和 Office 共用 LaTeX 符号、修饰、定界符及缺口表示。分式、根式、上下标、上下限、多重上下标及矩阵用 `$…$` 表达。结构不全时用标注来源的替代文字或在相应位置标出缺项，章节的 `formulas` 保存源片段与读值。
- [表格判别](../../src/ebook/ebook-layout.ts)按表头、跨度、边框、块内容与完整行形态区分单格正文容器、关系符居中的三列等式和数据表。数据表使用 `projectTable`，嵌套表在父单元格标记 `[table tables/N]`，表格资源保留子表位置与格内内容顺序。Markdown 导出在父格中展开子表。
- [图文标记](../../src/ebook/ebook-visual.ts)按标题、替代文字、相邻题注与内联 SVG 的可见文本生成 `[figure figures/N · alt "…"]` 和标签。行文中的短字图和装饰符首次提供图像地址，同源同读值的重复符号在原位保留文字，按已核验图像共用资源。`meta/figures/N/record.json` 记录每次出现的来源和可用性。行索引按出现序号记录生成标记在行或单元格中的偏移。[资源核对](../../src/ebook/ebook-figure-marks.ts)将不可用图像标成 `[image unavailable]` 并保留已有说明，同步调整注音与表格偏移。
- **资产与字体**：`ebook/ebook-images.ts` 与 `image/original-image.ts` 优先直传受支持原始栅格字节，SVG/需转码资产经 Sharp 按需规范化并由 `ebook/ebook-image-cache.ts` 缓存；外部 CSS 样式表含非法文本编码时由 `ebook-parser.ts` 与 `ebook-worker.ts` 跳过该样式表并记录 `EBOOK_EXPORT_STYLESHEET_ENCODING_INVALID`（标记样式字体不确定），不阻断章节正文读取；`ebook/ebook-fonts.ts` 与 `ebook/ebook-kindle-resources.ts` 执行 IDPF/Adobe 及 Kindle FONT 解混淆并由 `font/font-sfnt.ts` 校验；`ebook/ebook-media.ts` 校验并保留本包音视频原字节供离线 HTML 使用。

## 惰性加载、分块证据与导出

- 较长正文与 JSON 证据分别由 `ebook/ebook-body-storage.ts` 和 `ebook/ebook-evidence-store.ts` 分块压缩保存并附稀疏行检查点。JSON 证据按批次处理完整行，超长行按 Unicode 字符边界分段编码。每批最多并发压缩 8 个 128 KiB 块，按原序生成存储偏移和摘要。`ebook/ebook-evidence.ts` 将全部 `meta/figures/<K>/record.json` 合并写入单一共享 `figure-meta` 证据流，`ebook/ebook-projection.ts` 按图片内容摘要复合同源不可变 `ImageResource` 实例并按 `sourceSha256` 统计 `uniqueVisualObjectCount`（存在重复出现时在阅读首部同时披露唯一视觉资产数与内联出现次数）；原文档内有可校验字节范围的图片在阅读发布时由宿主从快照校验。注册表的电子书绑定索引指向每个图文资源所在的 payload 和键，使文字续读、图片查看和单章读取只需装载目标叶或相交块，无需装载整书状态。
- **隐藏内容与非线性章节**：`ebook-parser.ts` 静态识别 HTML `hidden` 属性与静态无条件 CSS `display: none`、`visibility: hidden`/`collapse`（豁免被正文链接指向的 EPUB3 弹窗脚注容器），将静态隐藏文本记录于章节 `hiddenBlocks` 并将 `linear="no"` 标记为 `nonlinear`。`ebook-projection.ts` 在存在隐藏内容时发布 `hidden/reading.txt`、`all/reading.txt` 及章节级 `hidden/sections/<N>/reading.txt`、`all/sections/<N>/reading.txt`。
- 电子书无固定物理页（拒绝原书 `page` 与整书 PNG 导出）；图片叶支持 `read_image` 与 PNG 导出，表格叶支持 CSV/TSV。
- `ebook/ebook-export.ts` 输出独立离线 HTML 目录包：每章保留源 DOM、CSS、竖排与本地化字体/图片/媒体，禁用脚本与外部请求，并在 `export-manifest.json` 记录清理与缺失依赖。

索引在 `[Units]` 下分别列出目录和章节，含阅读行区间及可用的图片和表格数量。章节正文由 `sections/<N>/reading.txt` 提供，章节源记录位于 `meta/sections/<N>/report.json` 的 `diagnostics` 字段。章节报告与正文共享章节范围，读取与导出按证据存储的行检查点定位源记录。表格使用 `tables/<K>`，结构与 HTML 分别保存在 `meta/tables/<K>/record.json` 和 `meta/tables/<K>/table.html`。全书结构与逐行映射位于 `meta/ir.json` 和 `meta/source-map.json`。

MOBI 最后一个分页符之后仅含空白、无属性的空锚点和文档外壳、且没有文件位置引用的尾段保留章节序号与源内容。该尾段按空结构处理，其他缺少阅读块的章节记录 `EBOOK_EMPTY_SECTION`。

启发式大纲在章节标签为“未知”等占位文本、首行缺少标题且无附加目录定位时，以 `excerpt` 显示选区内的可读摘录。章节标题与索引保留源值。未决私用字符的候选随 `characterRecovery` 存入章节证据，`meta/source-map.json` 中的 `unresolvedCharacters` 按章节、节点和字符偏移定位，`issues.txt` 提供候选样例。

## EPUB 音视频

[ebook-media.ts](../../src/ebook/ebook-media.ts) 依据包清单、已核对的文件头和源成员建立媒体索引。正文按 `src` 与 `source` 的声明顺序关联首个类型相符的本地原件，保留全部来源及每个出现位置。同一包成员共用 `media/K.ext`，编号按首次引用分配。[媒体目录](../../src/media-resources.ts)与原件说明选用各处一致的标题和替代文字。无可用原件的对象标明外部或不可用。视频封面保存在 HTML 和图片证据中。`read` 返回原件说明，`export(format="original")` 读取固定版本的包成员并核对长度和摘要。
