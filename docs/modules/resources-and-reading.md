# 资源与固定窗口阅读

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 资源协调、绑定与版本索引 | [document-resources.ts](../../src/document-resources.ts)、[resource-binding.ts](../../src/resource-binding.ts)、[version-list.ts](../../src/version-list.ts)、[embedded-office-resources.ts](../../src/embedded-office-resources.ts) | [resources-v4.test.js](../../test/resources-v4.test.js)、[alias-revisions.test.js](../../test/alias-revisions.test.js)、[version-list.test.js](../../test/version-list.test.js) |
| 阅读事实、语义告警与窗口候选 | [reading-facts.ts](../../src/reading-facts.ts)、[reading-semantics.ts](../../src/reading-semantics.ts)、[reading-navigation.ts](../../src/reading-navigation.ts)、[resource-window.ts](../../src/resource-window.ts)、[resource-projection.ts](../../src/resource-projection.ts) | [core-facts.test.js](../../test/core-facts.test.js)、[core-facts-regressions.test.js](../../test/core-facts-regressions.test.js) |
| PDF 原生文字提取与页级路由 | [pdf-worker-client.ts](../../src/pdf-worker-client.ts)、[pdf-worker.ts](../../src/pdf-worker.ts)、[pdf-resources.ts](../../src/pdf-resources.ts)、[pdf-routes.ts](../../src/pdf-routes.ts)、[pdf-reading-artifact.ts](../../src/pdf-reading-artifact.ts)、[pdf-native-*.ts](../../src/pdf-native-extraction.ts)、[pdfium-engine*.ts](../../src/pdfium-engine.ts) | [pdf-document-reading.test.js](../../test/pdf-document-reading.test.js)、[pdf-native-projection.test.js](../../test/pdf-native-projection.test.js)、[pdf-native-service.test.js](../../test/pdf-native-service.test.js)、[pdfium-public-reading.test.js](../../test/pdfium-public-reading.test.js) |

## 来源绑定与版本寻址

- 文档以文件名别名挂载（`docio://<alias>/<route>`，默认叶为 `reading.txt`）；同工作区内按 `sourceIdentity` + `world`（PDF 另含 `scope`）分配别名，同名文件以父目录或序号消歧。
- 每个公开别名维护递增整数版本并指向对应的私有 mount：
  - 首次观察到来源字节变化前，返回地址保持未版本化别名；变化之后默认返回锁定版本号的地址（`docio://<alias>/versions/<N>/<route>`）。
  - `docio://<alias>/versions` 分页列出已提交版本，仅做来源权限探测与索引读取，不触发解析。
- 绑定状态包含阅读配方（`ReadingRecipe`：`version`、行宽、`renderDpi`、`officeInputPolicy`、`grid`、后端指纹及 Office 代次）。配方变化时原路径可重建新绑定，历史版本保留旧表示。
- PPTX 中的嵌入 Office 文档挂载在 `<parent>/embedded/<name>`，递归深度受 `maxEmbeddedDepth`（默认 `4`）控制，访问时重新授权最外层来源。

## 结构化阅读事实与窗口候选

文本叶（`TextResource`）除正文行外保存三类结构化事实（定义见 [resource-types.ts](../../src/resource-types.ts)）：

| 事实 | 核心字段 | 作用 |
| --- | --- | --- |
| 告警 `ResourceAlert` | `code`, `message`, `severity`, `unit`, `source`, `impact`, `count`, `lines`, `params` | 驱动窗口注记优先级与语义质量（`degraded` / `deferred-visual` / `blocking`） |
| 引用 `ResourceReference` | `uri`, `label`, `kind`, `inline`, `lines`, `scope`, `role` | 绑定正文内联标记与整叶证据导航（`scope: 'document'`） |
| 单元 `TextUnits` | `kind` (`page`/`slide`/`sheet`/`section`), `total`, `spans`, `exact` | 标识窗口所处的文档单元范围及大纲起点 |

- `resource-projection.ts` 在长行折行时同步重映射块、单元跨度和引用行号。
- `resource-window.ts` 生成 `WindowCandidate`，按 `offset`/`limit`/`readMaxBytes` 截取正文行、附带跨表格/工作表续读表头上下文、并返回下一次续读的 `window.next.file_path` 与 `offset`。
- `readNavigation` 为 `pattern` 搜索与 `view="outline"` 提供冻结叶全行序列、单元跨度与标题起点；搜索做 NFKC 与大小写折叠、跨行软连接、PDF 软连字符及电子书注音双匹配，命中行保持原行号。

## PDF 原生文字管线

- [pdf-worker.ts](../../src/pdf-worker.ts) 使用 `@embedpdf/engine-runtime`（PDFium）提取文字与几何，并结合 `@cantoo/pdf-lib` 沿末次交叉引用解析源声明（`/ActualText`、`/ToUnicode`、MCID 结构树、Type 1 编码、嵌入字面 PUA 与软遮罩区域）。
- 原 PDF 整篇读取在单个任务中完成全部物理页并校验后一次发布 `pdf-document-text-v1`；指定 `page` 仅提取该页（可复用已缓存全文）。每页以生成的 `[page n]` 开头，与物理页图一一对应。
- 版面投影按需处理：横排中文错序字形重排、单列倒序/编号列表/评分栏流序（`pdf-native-flow-order.ts`）、独立描边分栏小片（`pdf-native-panels.ts`）、填充线条表格（`pdf-native-ruled-table.ts`）、行内样式与软连字符（`pdf-native-inline-styles.ts`）以及图像覆盖率/OCR 层提示（`pdf-native-visual-coverage.ts`）。原 PDF 与 Word 布局 PDF 共用此提取器。

## 常见资源路由模式

| 路由 | 含义 |
| --- | --- |
| `reading.txt` / `versions` / `versions/<N>/...` | 根阅读正文、版本列表、指定历史版本 |
| `pages/<n>/reading.txt`, `pages/<n>/image.png`, `pages/<n>/{data,source-map}.json` | PDF 物理页正文、页图与页级证据 |
| `slides/<n>/reading.txt`, `slides/<n>/image.png`, `slides/<n>/figures/<k>/image.png`, `slides/<n>/tables/<k>/grid.txt` | 演示稿单页正文、页图、内嵌图与表格 |
| `sheets/s<N>/reading.txt`, `sheets/s<N>/ranges/<A1-B2>/{reading.txt,grid.txt,image.png}`, `sheets/s<N>/cells/<A1>.json`, `.../recalculated/...` | 工作表/选区正文、网格、区域图、单格详情与重算结果 |
| `sections/<n>/reading.txt`, `body/figures/<n>/image.png` | 电子书章节正文与内嵌图 |
| `index.txt`, `diagnostics.txt`, `issues.txt`, `data.json`, `source-map.json`, `page-index.json` | 目录、诊断、结构数据与来源映射 sidecar |
