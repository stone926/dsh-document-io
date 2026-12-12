# 电子书阅读

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 格式探测、线程调度与 Worker 入口 | [ebook-format.ts](../../src/ebook-format.ts)、[ebook-reader.ts](../../src/ebook-reader.ts)、[ebook-worker.ts](../../src/ebook-worker.ts)、[ebook-worker-failure.ts](../../src/ebook-worker-failure.ts)、[node-document-jobs.ts](../../src/node-document-jobs.ts) | [ebook-service.test.js](../../test/ebook-service.test.js)、[ebook-worker-failure.test.js](../../test/ebook-worker-failure.test.js) |
| EPUB / MOBI / KF8 结构解析与样式 | [ebook-parser.ts](../../src/ebook-parser.ts)、[ebook-archive.ts](../../src/ebook-archive.ts)、[ebook-xml.ts](../../src/ebook-xml.ts)、[ebook-mobi.ts](../../src/ebook-mobi.ts)、[ebook-kf8-text.ts](../../src/ebook-kf8-text.ts)、[ebook-styles.ts](../../src/ebook-styles.ts)、[ebook-reading.ts](../../src/ebook-reading.ts) | [ebook-parser.test.js](../../test/ebook-parser.test.js)、[ebook-reading-quality.test.js](../../test/ebook-reading-quality.test.js)、[ebook-mobi-real.test.js](../../test/ebook-mobi-real.test.js) |
| 图片、字体、CSS 与媒体资产 | [ebook-images.ts](../../src/ebook-images.ts)、[ebook-image-source.ts](../../src/ebook-image-source.ts)、[ebook-image-cache.ts](../../src/ebook-image-cache.ts)、[ebook-assets.ts](../../src/ebook-assets.ts)、[ebook-package.ts](../../src/ebook-package.ts)、[ebook-fonts.ts](../../src/ebook-fonts.ts)、[ebook-css-resources.ts](../../src/ebook-css-resources.ts)、[ebook-kindle-resources.ts](../../src/ebook-kindle-resources.ts)、[ebook-media.ts](../../src/ebook-media.ts) | [ebook-images.test.js](../../test/ebook-images.test.js)、[ebook-fonts.test.js](../../test/ebook-fonts.test.js)、[ebook-css-resources.test.js](../../test/ebook-css-resources.test.js)、[ebook-media.test.js](../../test/ebook-media.test.js) |
| 投影、分块证据与离线 HTML 导出 | [ebook-projection.ts](../../src/ebook-projection.ts)、[ebook-body-storage.ts](../../src/ebook-body-storage.ts)、[ebook-evidence.ts](../../src/ebook-evidence.ts)、[ebook-evidence-store.ts](../../src/ebook-evidence-store.ts)、[ebook-export.ts](../../src/ebook-export.ts)、[ebook-warning-policy.ts](../../src/ebook-warning-policy.ts) | [ebook-integration.test.js](../../test/ebook-integration.test.js)、[ebook-compact-evidence.test.js](../../test/ebook-compact-evidence.test.js)、[ebook-export.test.js](../../test/ebook-export.test.js) |

## 容器解析与结构投影

- 支持 `.epub`、`.azw3`、`.mobi`（无 DRM，DRM/加密内容返回 `DOCUMENT_ENCRYPTED`），解析运行在独立 Node Worker 线程（`ebook-worker.ts`，队列由 `NodeDocumentJobs` 按 `maxQueuedJobs` 调度，V8 堆上限由 `resolveWorkerHeapMb(config, 'default' | 'image')` 决定；触发 Worker V8 内存上限时返回带 `memory-exhausted` 原因的 `DOCUMENT_TOO_LARGE` 诊断）。`ebook-parser.ts` 预索引目录深度与章节/锚点/位置映射表并在章节阶段执行保守序列化下界校验，`ebook-worker.ts` 以 64 KiB 分块流式写出 `ebook.json`、`line-index.json` 与 `ebook-images.json` 并实时校验 `maxArtifactBytes`。
- **章节来源**：EPUB 按 OPF spine 顺序并按需追加正文/导航实际链接的本包补充 HTML（`supplemental: true`）；MOBI6 从已验证记录按 `pagebreak` 分段并保留 `filepos`；AZW3/KF8 经 `@lingo-reader/mobi-parser` 取 spine 与目录，由 `ebook-kf8-text.ts` 从原始记录与 FDST 重建章节与 `kindle:pos`/`aid` 锚点。
- **HTML 与阅读语法**：`parse5` 静态解析（EPUB XHTML 预处理非 void 自闭合标签，剥离脚本并拒绝外部加载），投影保留标题、列表、代码块（`[code]`）、Ruby 注音（`基字(读音)`，搜索同时匹配基文与读音）、上下标（`_{…}`/`^{…}`）、局部小字（`[small: …]`）、批注/脚注（`[note: …]`/`[noteref: …]`）、MathML 源片段、共享嵌套表格（`projectTable`）与图片/媒体占位（`[figure body/figures/N/image.png]`，可选 `; alt="..."`，并附 `body/figures/N/meta.json`）；文本保留原有的 CJK 兼容字符与部首。EPUB 在含 PUA 的文本节点上按实际 CSS 字体、字体资源及内嵌字符映射判定读法。适用范围或读值未决时显示 `[U+XXXX]`，章节记录 `SYMBOL_PUA_UNMAPPED`。MOBI/KF8 的 CSS 若明确选用 Kindle FONT 记录，则先按记录编号和编码解出字面。MathML 标记的运算符、数值及标识符角色可为已经存在的竞争读法提供启发式线索。原 XHTML、变更位置、原字符以及已采用字体的原始与解混淆摘要保存在来源数据中。离线 HTML 导出在同一源位置重放该版读值。
- **资产与字体**：`ebook-images.ts` 与 `original-image.ts` 优先直传受支持原始栅格字节，SVG/需转码资产经 Sharp 按需规范化并由 `ebook-image-cache.ts` 缓存；`ebook-fonts.ts` 与 `ebook-kindle-resources.ts` 执行 IDPF/Adobe 及 Kindle FONT 解混淆并由 `font-sfnt.ts` 校验；`ebook-media.ts` 校验并保留本包音视频原字节供离线 HTML 使用。

## 惰性加载、分块证据与导出

- 较长正文与 JSON 证据分别由 `ebook-body-storage.ts` 和 `ebook-evidence-store.ts` 分块压缩保存并附稀疏行检查点；`ebook-evidence.ts` 将全部 `body/figures/<K>/meta.json` 合并写入单一共享 `figure-meta` 证据流，`ebook-projection.ts` 按图片内容摘要复合同源不可变 `ImageResource` 实例并按 `sourceSha256` 统计 `uniqueVisualObjectCount`（存在重复出现时在阅读首部同时披露唯一视觉资产数与内联出现次数）；注册表发布独立的电子书绑定索引，使文字续读、图片查看和单章读取只需装载目标叶或相交块，无需装载整书状态。
- 电子书无固定物理页（拒绝原书 `page` 与整书 PNG 导出）；图片叶支持 `view="image"` 与 PNG 导出，表格叶支持 CSV/TSV。
- `ebook-export.ts` 输出独立离线 HTML 目录包：每章保留源 DOM、CSS、竖排与本地化字体/图片/媒体，禁用脚本与外部请求，并在 `export-manifest.json` 记录清理与缺失依赖。
