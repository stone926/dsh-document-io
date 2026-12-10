# 资源与固定窗口阅读

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 资源协调、绑定与版本索引 | [document-resources.ts](../../src/document-resources.ts)、[resource-binding.ts](../../src/resource-binding.ts)、[resource-index.ts](../../src/resource-index.ts)、[version-list.ts](../../src/version-list.ts)、[embedded-office-resources.ts](../../src/embedded-office-resources.ts) | [resources-v4.test.js](../../test/resources-v4.test.js)、[alias-revisions.test.js](../../test/alias-revisions.test.js)、[version-list.test.js](../../test/version-list.test.js)、[virtual-resource-system.test.js](../../test/virtual-resource-system.test.js) |
| 阅读事实、语义告警与窗口候选 | [reading-facts.ts](../../src/reading-facts.ts)、[reading-semantics.ts](../../src/reading-semantics.ts)、[reading-navigation.ts](../../src/reading-navigation.ts)、[resource-window.ts](../../src/resource-window.ts)、[resource-projection.ts](../../src/resource-projection.ts) | [core-facts.test.js](../../test/core-facts.test.js)、[core-facts-regressions.test.js](../../test/core-facts-regressions.test.js) |
| PDF 原生文字提取与页级路由 | [pdf-worker-client.ts](../../src/pdf-worker-client.ts)、[pdf-worker.ts](../../src/pdf-worker.ts)、[pdf-resources.ts](../../src/pdf-resources.ts)、[pdf-routes.ts](../../src/pdf-routes.ts)、[pdf-reading-artifact.ts](../../src/pdf-reading-artifact.ts)、[pdf-native-*.ts](../../src/pdf-native-extraction.ts)、[pdfium-engine*.ts](../../src/pdfium-engine.ts) | [pdf-document-reading.test.js](../../test/pdf-document-reading.test.js)、[pdf-native-projection.test.js](../../test/pdf-native-projection.test.js)、[pdf-native-service.test.js](../../test/pdf-native-service.test.js)、[pdfium-public-reading.test.js](../../test/pdfium-public-reading.test.js) |

## 来源绑定与版本寻址

- 文档以文件名别名挂载（`docio://<alias>/<route>`，默认叶为 `reading.txt`）；同工作区内按 `sourceIdentity` + `world`（PDF 另含 `scope`）分配别名，同名文件以父目录或序号消歧。
- 每个公开别名维护递增整数版本并指向对应的私有 mount：
  - 首次观察到来源字节变化前，返回地址保持未版本化别名；变化之后默认返回锁定版本号的地址（`docio://<alias>/versions/<N>/<route>`）。
  - `docio://<alias>/versions` 分页列出已提交版本（含状态、触发原因、观测时间、字节大小、短 SHA-256、单元计数与版本根 URI），仅做来源权限探测与索引读取，不触发解析。
- 绑定状态包含阅读配方（`ReadingRecipe`：`version`、行宽、`renderDpi`、`officeInputPolicy`、`grid`、后端指纹及 Office 代次）。配方变化时原路径可重建新绑定，历史版本保留旧表示。
- PPTX 中的嵌入 Office 文档挂载在 `<parent>/embedded/<name>`，递归深度受 `maxEmbeddedDepth`（默认 `4`）控制，在 `parseResourceUri` 与提取层共享校验，访问时重新授权最外层来源。
- `parseResourceUri` 将合法 URI 归类为三级节点（Level A 文档/版本/嵌入/基线根、Level B 结构单元/对象容器、Level C 终端叶），折叠路由段多余连续斜线，并对 `<mount>` 中的未编码空格与括号执行幂等重编码匹配；图像叶多 DPI 变体按 `dpi` 保存在 `ImageResource.variants` 中，公开路由统一为规范 `<base>/image.png`。

## 结构化阅读事实与窗口候选

文本叶（`TextResource`）除正文行外保存三类结构化事实（定义见 [resource-types.ts](../../src/resource-types.ts)）：

| 事实 | 核心字段 | 作用 |
| --- | --- | --- |
| 告警 `ResourceAlert` | `code`, `message`, `severity`, `unit`, `source`, `impact`, `count`, `lines`, `params` | 驱动窗口注记优先级与语义质量（`degraded` / `deferred-visual` / `blocking`） |
| 引用 `ResourceReference` | `uri`, `label`, `kind`, `inline`, `lines`, `scope`, `role` | 绑定正文内联标记与整叶证据导航（`scope: 'document'`） |
| 单元 `TextUnits` | `kind` (`page`/`slide`/`sheet`/`section`), `total`, `spans`, `exact` | 标识窗口所处的文档单元范围及大纲起点 |

- `resource-projection.ts` 在长行折行时同步重映射块、单元跨度和引用行号；`resource-index.ts` 在紧凑 `source-map.json` 中透传合并块的 `mergedBlockIds` 与联合外包框。
- `resource-window.ts` 生成 `WindowCandidate`，按 `offset`/`limit`/`readMaxBytes` 截取正文行、附带跨表格/工作表续读表头上下文、并返回下一次续读的 `window.next.file_path` 与 `offset`；整篇阅读窗口中，`presentation/notes.ts` 将同一告警码、同一单元类型且参数一致的跨单元（`page` / `slide` / `section`）注记聚合为带页码范围的单条注记（同时保留 PDF 单页多原因解码摘要），并在 `view="image", pages="..."` 建议中保持合法页选上限。
- `readNavigation` 为 `pattern` 搜索与 `view="outline"` 提供冻结叶全行序列、单元跨度与标题起点；搜索做 NFKC 与大小写折叠、跨行软连接、PDF 软连字符及电子书注音双匹配，命中行保持原行号。

## PDF 原生文字管线

- [pdf-worker.ts](../../src/pdf-worker.ts) 使用 `@embedpdf/engine-runtime`（PDFium）提取文字与几何，并结合 `@cantoo/pdf-lib` 沿末次交叉引用解析源声明（`/ActualText`、`/ToUnicode`、MCID 结构树、Type 1 编码及锁定 TeX/AMS 数学字形表 `tex-math-glyph-list.json`、C0 控制字节 Type 1 恢复、嵌入字面 PUA 与 SFNT `name`/`maxp` 核验、原样回显 PUA 的无变更 `/ActualText` 保留锁定符号字体证据、软遮罩区域）；`pdf-native-declaration-objects.ts` 审计字体编码可信度（含损坏的 `ToUnicode`、Symbolic 自定义 `/Differences`、无 `/Encoding` / 有效 `/ToUnicode` / Unicode `cmap` 的 Symbolic TrueType 字体，以及无有效 `/ToUnicode` 映射且无 Unicode `cmap` 的 `Type0` `Identity-H`/`Identity-V` `CIDFontType0`/`CIDFontType2` 字体），命中时记录 `PDF_FONT_ENCODING_UNVERIFIED` 并为对应字符加注 `<span data-pdf-encoding="unverified">`；`pdf-native-source.ts` 通过锁定 `symbol-maps.json` 解码符号字体（Wingdings / Webdings / Symbol 等）中的 C1 控制字节（`0x80`–`0x9F`）与未映射传统单字节（排除 `/ActualText` 范围并从控制字符告警计数中排除已解码字节）。
- 原 PDF 整篇读取在单个任务中完成全部物理页并校验后一次发布 `pdf-document-text-v1`；当整篇页数达到 `120` 页且宿主可用并行度 `>= 2` 时，`pdf-native-extraction.ts` 通过 `worker_threads` 复用 `pdf-worker.js` 将连续页区间分发至至多 6 个并行分块并按物理页序流式拼接（输出与单线程逐字节一致）。指定 `page` 仅提取该页（可复用已缓存全文）。每页以生成的 `[page n]` 开头，与物理页图一一对应。
- 版面投影按需处理：横排中文错序字形重排、单列倒序/编号列表/评分栏流序（`pdf-native-flow-order.ts`）、独立描边分栏小片（`pdf-native-panels.ts`）、填充线条表格（`pdf-native-ruled-table.ts`）、未声明折行软连字符哨兵 `U+FFFE`（`isHyphen`）还原为 `-` 并记录 `wrapHyphenOffsets` / `softHyphens`（保留 `raw.json` 原始 `nativeText` 并由 `pdf-declaration-validation.ts` 逐字核验）、`unicode-text.ts` 执行 CJK 兼容汉字 `NFC` 规范化、汉字词内康熙部首统一与 CJK/数字语境软连字符 `U+00AD` 还原为 `-`、行内样式与软连字符（`pdf-native-inline-styles.ts`）以及图像覆盖率/OCR 层提示（`pdf-native-visual-coverage.ts`）。原 PDF 与 Word 布局 PDF 共用此提取器。

- `pdf-native-cff.ts` 解析 Type 1C 和 OpenType 的 CFF 1 名称型字体。简单字体的字符码按 PDF Differences、显式基础编码和内嵌编码的相应优先次序绑定。字形恢复证据包含流引用、程序 SHA-256、GID、字形名和编码来源。符号字体或缺少标准基础编码的字体会核对私有字形与 ToUnicode 的实际覆盖范围。无法核实的字符保留在所在行，并用字体告警和 `data-pdf-encoding="unverified"` 标出。
- 嵌入 CFF 的私用区字符依赖已绑定的源字形证据。已匹配的编码和字形表确认缺字时，读数保留私用区码位标记并记录 `embedded-font-notdef`。程序或来源不可核实时记录 `unverified-embedded-font-glyph`。CFF 中未恢复的控制字节保留为转义文本。
- `pdf-native-script-geometry.ts` 以相邻正文字的字号、水平基线和墨迹边界判定前置或后置角标。`pdf-native-split-script.ts` 以相接字框、共享正文基线及横线位置判定跨物理行的角标。合并映射记录 `mergedSourceLines`、`mergedJoiners` 和 `rejoin-split-script-line`。连续声明以完整的 `declarationRange` 记录，有间隔的声明按原行列入 `sourceLineDeclarationRanges`。物理行和源文本保存在 `raw.json`。粗体数值证据取自 100 至 1000 范围内的字重，显式粗体字体名也参与判定。
- PDFium 的可见路径按页面和嵌套 Form 的变换矩阵投到同一坐标系。实心或描边箭杆与箭头几何匹配后移出行内横线候选。图元依空间网格聚类，结合箭杆、短标签、斜曲线和复杂轮廓判定图形区域。`raw.json` 的 `vectorDiagramClusters` 记录区域范围，正文给出物理页图入口。达到空间分析预算时附上 `PDF_VECTOR_GEOMETRY_INCOMPLETE`。

## 常见资源路由模式

| 路由 | 含义 |
| --- | --- |
| `reading.txt` / `index.txt` / `versions` / `versions/<N>` | 根阅读正文、四段式全景导航单、版本账本、指定历史版本根 |
| `issues.txt` / `diagnostics.json` / `source-map.json` / `data.json` / `provenance.json` | 按影响度分组问题账本、结构化诊断与覆盖率、按行单调递增紧凑来源映射、结构化 IR、转换/嵌入血统 |
| `pages/<n>/{reading.txt,image.png,data.json,source-map.json,diagnostics.json}` | PDF 物理页正文、页图（支持按需 `dpi`）与页级证据 |
| `slides/<n>/{reading.txt,notes.txt,image.png,data.json,source-map.json,diagnostics.json}`, `slides/<n>/figures/<k>/{image.png,meta.json}`, `slides/<n>/tables/<k>/{grid.txt,table.html,data.json}`, `embedded-documents/{index.txt,data.json}` | 演示稿单页正文、演讲者备注、页图、内嵌图、表格与嵌入件清单 |
| `audit.json`, `sheets/<N>/{reading.txt,grid.txt,image.png,data.json,audit.json,source-map.json,diagnostics.json}`, `sheets/<N>/cells/<A1>.json`, `sheets/<N>/ranges/<A1-B2>/...`, `recalculated/...` | 工作簿审计、工作表/选区正文、网格、区域图、提取 IR、单格详情与同构重算基线 |
| `sections/<n>/{reading.txt,meta.json}`, `body/figures/<k>/{image.png,meta.json}`, `body/tables/<k>/{grid.txt,table.html,data.json}` | 电子书章节正文、元数据、内嵌图与表格 |
