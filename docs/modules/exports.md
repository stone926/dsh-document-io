# 导出与文件提交

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 便携导出编排、Office 转换与各格式组装 | [portable-export.ts](../../src/portable-export.ts)、[portable-text.ts](../../src/portable-text.ts)、[export-options.ts](../../src/export-options.ts)、[office-export.ts](../../src/office-export.ts)、[office-conversion.ts](../../src/office-conversion.ts)、[pptx-export.ts](../../src/pptx-export.ts)、[word-export.ts](../../src/word-export.ts)、[ebook-export.ts](../../src/ebook-export.ts) | [export-service.test.js](../../test/export-service.test.js)、[ebook-export.test.js](../../test/ebook-export.test.js)、[phase1-office-enhancements.test.js](../../test/phase1-office-enhancements.test.js) |
| 宿主 `export` 工具、排他提交与展示 | [host/export-tool.ts](../../src/host/export-tool.ts)、[host/export-files.ts](../../src/host/export-files.ts)、[host/binary-publication.ts](../../src/host/binary-publication.ts)、[presentation/export.ts](../../src/presentation/export.ts) | [export-publication.test.js](../../test/export-publication.test.js)、[adapter.test.js](../../test/adapter.test.js) |

## 支持格式与选择规则

必填参数为 `file_path` 与 `format`，可选参数为 `output_dir`、`pages`、`sheet`、`range`、`include_assets`、`recalculate`、`dpi`。原文件路径可直接导出；`docio://` 叶已固定选择，拒绝叠加选择器。

| `format` | 输出语义 | 适用范围与说明 |
| --- | --- | --- |
| `text` | 完整选定正文（无工具 envelope 与展示行号） | 全格式 |
| `markdown` / `html` | 展开完整表格与结构标记，按策略本地化资产 | 全格式；电子书 HTML 保留独立章节 DOM/CSS 与本地媒体 |
| `json` | Word 为 `word-reading-v1`，PDF 为 `pdf-native-text-v1`，显式 JSON 叶保留所选证据，其余为原生 IR | 全格式 |
| `csv` / `tsv` | 保留原值与公式并附 `semantics.json`（搭配 `recalculate=true` 可导出重算后视图） | 仅单张工作表/选区或单张表格资源 |
| `png` | 渲染页图、图像叶或工作表区域图（支持 `dpi` 24–600） | 文档须显式传 `pages` 或工作表 `sheet`（可选 `range`）；受 `maxDocumentPages` 与 `maxArtifactBytes` 约束；不要求视觉模型路由 |
| `source` | 源文件原字节或对象 `source.xml` 子树 | 仅 Word 资源支持 |
| `pdf` / `docx` / `odt` / `xlsx` / `ods` / `pptx` / `odp` | 通过 `ctx.officeKit` 转换整份 Office 文档并经容器/文件头校验，以源主名与目标扩展名提交（缺失字体记入 `notes` 与 `manifest.json`） | Word (`doc`/`docx`) → `pdf`/`docx`/`odt`；Excel (`xls`/`xlsx`) → `pdf`/`xlsx`/`ods`；PowerPoint (`ppt`/`pptx`) → `pdf`/`pptx`/`odp`；拒绝与 `pages`/`sheet`/`range`/`include_assets`/`dpi` 组合 |

- `recalculate` 仅适用于 XLS/XLSX 工作簿：搭配 `xlsx`/`ods` 直接交付公式重算后的工作簿文件；搭配 `pdf` 先重算再转 PDF；搭配 `csv`/`tsv`/`text`/`markdown`/`html`/`json`（XLSX）导出重算后视图。
- `include_assets` 仅适用于 `text`/`markdown`/`html`/`json`（Word 的 `text`/`markdown`/`html` 默认 `true`，其余默认 `false`），复制资产到 `assets/` / `evidence/` 并写入 `assets.json`；相同字节的文件按内容摘要去重。
- 导出遵守所选内容版本且不消费别名上的内容变化提示。

## 目录 Bundle 提交流程

1. 省略 `output_dir` 时在工作区 `.agents/docio/export/` 下分配唯一目录；显式 `output_dir` 必须不存在（绝不覆盖或合并既有目录，禁止指向源文件或内部 cache/resources）。
2. 通过宿主 LocalFileSystem 解析目标、检查 sandbox/write-intent 并排他创建目录与 ownership marker；对 `source` 及 Office 转换产出的新建二进制主文件通过内部 `binaryExportIntents` 豁免 `mutation-guard`（仅目标不存在时生效）。
3. 二进制与文本载荷经同目录暂存与排他硬链接发布（`host/binary-publication.ts`）；清单 `files[].relativePath` 跨平台统一使用 `/` 分隔。
4. 最后写入 `manifest.json` 作为完成记录。未提交前失败仅回滚可证明由本任务写入的文件，无法清完时在错误 DTO 的 `residualPath` 记录残留目录；`manifest.json` 落盘后不删除已提交 bundle。
