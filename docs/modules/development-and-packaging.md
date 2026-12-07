# 开发验证与发布边界

| 关注点 | 主要入口 |
| --- | --- |
| 配置与默认真理源 | [config.ts](../../src/config.ts)（`Config`、`DEFAULT_CONFIG`、`resolveConfig`、`resolveWorkerHeapMb`） |
| 构建与发布脚本 | [scripts/build.mjs](../../scripts/build.mjs)、[scripts/release.mjs](../../scripts/release.mjs)、[package.json](../../package.json) |
| 注释与包验收检查 | [scripts/comment-lint.mjs](../../scripts/comment-lint.mjs)、[scripts/test-package.mjs](../../scripts/test-package.mjs)、[scripts/test-release-install.mjs](../../scripts/test-release-install.mjs) |
| 语料审计与回归 | [test/audit-documents.mjs](../../test/audit-documents.mjs)、[test/manual-documents.mjs](../../test/manual-documents.mjs)、[test/audit-contracts.js](../../test/audit-contracts.js) |

## 配置和依赖的事实来源

- [package.json](../../package.json)：Node 包、宿主 peers、grid 依赖、电子书依赖兼容范围和发布白名单。
- [config.ts](../../src/config.ts) 的 `Config`、`DEFAULT_CONFIG`、`resolveConfig` 与 `resolveWorkerHeapMb`：所有插件配置字段及其默认值的单一定义来源，同时导出给宿主 UI、adapter、服务与 worker 使用；[document-service.ts](../../src/document-service.ts) 的 `DEFAULTS` 直接转出 `DEFAULT_CONFIG`，[grid.ts](../../src/grid.ts) 的 `GRID_DEFAULTS` 各项默认均引自 `DEFAULT_CONFIG`，边界和单位见 [表格模块](workbooks-and-grids.md)。
- [cli.ts](../../src/cli.ts) 提供 `docio doctor` 诊断入口。
- [doctor.ts](../../src/doctor.ts) 检查 Node PDFium 的 `pdfText` 和 `pdfRender`，以及 XLSX 和 PPTX 的合成自检。合成 DOC 自检验证原始二进制正文。共享 provider 的挂载状态由目标宿主确认。

## TypeScript 与构建产物

Node 源码位于 `src/**/*.ts`，编译设置见 [tsconfig.json](../../tsconfig.json)：`strict`、`noUncheckedIndexedAccess`、ES2022、NodeNext ESM、类型声明和 `noEmitOnError`。源码使用 `.js` import 后缀，输出后可由 Node 直接解析。运行入口为 `dist/index.js`，公开类型入口为 `dist/index.d.ts`。

[build.mjs](../../scripts/build.mjs) 提供 `build:dev` 和 `build:prod`。开发构建由 tsc 生成模块化 ESM、声明、source map 和 JSON 合同到 `dist/`；`dev` 同时监听 TypeScript 与 JSON 合同。生产构建先做严格检查及声明生成，再以锁定的 esbuild 0.28.2 合并、压缩 Host 与 CLI，保留函数/类名及协议字段，第三方包保持 external。`build` 是生产构建别名。

生产包根为 `.local/production/package`，包含 `dist/index.js`、`dist/cli.js`、`dist/ebook-worker.js`、`dist/xlsx-worker.js`、`dist/word-worker.js`、`dist/pdf-worker.js`、`dist/office-worker.js`、声明闭包、JSON 合同及符号表。包管理器通过锁定的 `@embedpdf/engine-runtime` 安装插件使用的 PDFium 运行时及平台资产。`@deepseek-ai/dsh-office-kit` 是可选宿主 peer，其运行时由共享服务管理。生产构建只清理自己的暂存目录，开发 `dist` 独立保留。`package-root.ts` 以入口所在的 `dist/` 定位包根，schema 与 worker 由包根定位。源码与暂存 manifest 分离，暂存 manifest 不含开发依赖、构建脚本或 `docioBuild` 元数据，`bin.docio` 指向 CLI。

`build-manifest.json` 记录生产模式、Node/tsc/esbuild 版本、npm 依赖锁 SHA-256、文件大小/哈希、external 声明、锁定 host peers 和 bundle outputs。构建检查 metafile 的输入均来自 `src/`、输出 external 均有声明。source map 含 sourcesContent，单独保存在 `maps/`；map 和 metafile 随发布档案归档，默认不进入 tarball。构建的目录锁阻止重叠写入；输出路径和删除目标检查拒绝 symlink/junction。

领域类型分别在 `service-types.ts`、`worker-types.ts`、`office-types.ts`、`grid-types.ts` 和 `resource-types.ts` 中维护。原生 provider、JSON 与 worker 协议的运行时验证继续保留；类型检查不能证明外部内容已通过验证。

## 验证入口

在仓库根执行 `npm ci --ignore-scripts` 安装锁定的生产依赖、宿主 peers 和开发依赖。Node 测试导入 `dist`，覆盖宿主实际加载的构建产物。语料审计还会核对实际宿主版本和锁定的生产依赖版本。

| 命令 | 执行内容 |
|---|---|
| `npm run lint:comments` | 检查插件源码和配置中的注释 |
| `npm run test:comments` | 测试注释检查的文件范围、语法解析和保留项匹配 |
| `npm run typecheck` | 严格源码检查及 `test/types` 领域合同编译检查；错误 variant 用 `@ts-expect-error` 保证不能混用 |
| `npm run build` / `build:prod` | 生成独立生产暂存包与可审计清单 |
| `npm run build:dev` | 模块化编译 ESM/声明/source map 并复制 JSON schema |
| `npm run test:build` | 独立 checkout 无旧 dist 构建、external/map/资源审计与目录边界回归 |
| `npm test` | 先构建，再运行 Node 测试 |
| `npm run test:unit` | 重建开发 `dist` 后运行 Node 测试 |
| `npm run test:package -- <tgz>` | 验收指定 tarball；无参数时从生产暂存包创建候选。仓库外安装并检查公开入口、Host 工具、doctor、声明与 provider 共存，证据绑定 tarball SHA-256 |
| `npm run test:install -- <tgz>` | 验证发布 tarball 能在隔离 DSH profile 中安装 |
| `npm run check` | 注释检查及其回归测试、typecheck、Node 构建/测试及 package 检查 |

注释检查扫描 Git 工作树中跟踪和未忽略的 UTF-8 插件文件，覆盖 JavaScript、TypeScript、PowerShell、JSON、JSONC、YAML、TOML、`.gitignore` 和 `.npmignore`。语法解析区分注释与字符串、正则及配置字面量。检查使用 Git，PowerShell 文件由 `pwsh` 解析，在 Windows 上也可使用系统的 Windows PowerShell。

保留清单按插件相对路径、注释原文及其前后最近的非空文本逐条匹配解释器指令、编译器指令和第三方归属说明。未匹配、重复或已失效的条目会令检查失败。Windows CI 对已有保留清单的 PR 目标提交比较路径和原文，拒绝扩充条目。[保留清单](../../scripts/comment-lint-baseline.json)

Word 测试用合成 DOCX 驱动已编译的 Node 读取线程，覆盖 OMML、EQ、嵌入 OLE、行式图和带位置的 XML 证据。

`test:package` 的 `DSH_DOCUMENT_TEST_NPM_CACHE` 可指定复用下载缓存。安装在仓库外新建空 consumer，npm 校验缓存 tarball 的完整性。默认使用测试私有缓存。安装后的宿主冒烟检查 PDF、EPUB、PPTX、含 Symbol、OMML、EQ、OLE 公式和 BMP 图片的 DOCX，以及原始 DOC 的读取路径。

| 范围 | 代表测试 |
|---|---|
| PDF 原生整篇、页标记、投影及物理页像素 | `pdf-document-reading.test.js`、`pdfium-public-reading.test.js` |
| host/schema/回放/子 agent | `adapter.test.js`、`host-contract.test.js` |
| journal/缓存/取消 | `resources-v4.test.js`、`service.test.js`、`supervisor.test.js` |
| 表格与值 | `grid.test.js`、`xlsx-sheet.test.js`、`xlsx-inspection.test.js` |
| 页映射、inline、图像 | `pdf-native-projection.test.js`、`picture-resources.test.js` |
| Office/native 边界 | `office*.test.js`、`real-office.test.js`、`container-preparation.test.js` |

`node scripts/generate-fixtures.mjs <directory>` 生成 PDF、DOCX、PPTX 和 XLSX。`DSH_DOCUMENT_TEST_FIXTURES` 指向该目录时，`adapter.test.js` 同时使用生成文件和 `test/fixtures/office` 的 DOC、PPT 和 XLS，验证 DSH read/export、会话复播和模型适配器。设置 `DSH_DOCUMENT_OFFICE_REAL=1` 开启二进制 Office 转换用例，`DSH_DOCUMENT_RANGE_REAL=1` 开启区域渲染用例。区域用例调用 `generate-office-range.mjs` 构造带样式的可见、隐藏工作表和 60,000 行取消样本，并解码实际返回的 PNG 统计像素。

Office 用例在系统临时目录或 `DSH_DOCUMENT_TEST_TEMP_ROOT` 下建立私有目录，由 Node 和 Office 引擎共用。Windows 遇到完整性或访问失败时，错误信息包含临时路径和终端运行建议。[原生测试目录](../../test/native-office-scratch.js)

Windows CI 检查固定 DSH peers 的兼容性、注释、类型、构建、单元和包测试。Ubuntu 运行 Node 单元测试。手动 `run_real_backends` 在 Ubuntu 执行 PDFium 文字和页图测试，并通过固定版本的 DSH Office provider 在 Windows 执行七格式适配器集成与原生区域图用例，在 Linux 执行 WASM 区域图用例。每个后端作业校验 JUnit 中的实际执行用例数和失败、错误、跳过状态。[CI 工作流](../../.github/workflows/check.yml)

## 打包与安装

发布包包含运行用 JavaScript、声明、JSON 合同和符号表，以及 DSH patch、README、许可证和第三方声明。

从干净的源码提交运行 `npm run release -- pack` 构建和检查包，并记录完整 Git commit、包版本及包的完整性。使用同一 tarball 在目标 DSH profile 安装，并保留给后续包发布。实现见 [release.mjs](../../scripts/release.mjs)。

## 语料审计

[audit-documents.mjs](../../test/audit-documents.mjs)、[manual-documents.mjs](../../test/manual-documents.mjs)、[audit-contracts.js](../../test/audit-contracts.js) 用于显式指定的本机样本。

runner 经宿主 `Config` 解析默认值，复读根 URI 验证 canonical value 相同，并分别抽查返回的 native/IR/source-map/figure metadata/embedded image/page image 引用。`--smoke` 限定首窗/一次续读和 PDF 第一页导出；完整 runner 也有续读上限和无进展保护。审计保存操作摘要、选择、代码/来源/产物 hash，不把正文塞进统计。私有样本、完整输出和会话/附件数据不得写入本开发文档或 package fixture。

安装包语料模式 `npm run test:corpus -- --mode installed --tarball <tgz> --input <corpus> --workspace <workspace> --output <audit-directory>` 在仓库外安装指定 tarball，经公开 `apply()` 注册 Host read/export 工具。审计以收到的 tarball SHA-256 绑定发布产物。

开发模式记录 `development` 并使用模块级诊断。安装模式通过公开工具合同获取证据。

开发模式 `npm run test:corpus -- --input <corpus> --workspace <workspace> --output <audit-directory>` 使用 `npm run build:dev` 生成的模块和本机 DSH `0.2.2-rc.5`。`DSH_RUNTIME_ROOT` 可指定宿主安装目录。

可选私有回归样本使用 `DSH_DOCUMENT_CORPUS` 指定含格式子目录的数据集，使用 `DSH_DOCUMENT_EBOOK_SAMPLES` 指定 Alice 电子书样本目录。二进制 Word 回归可用 `DSH_DOCUMENT_LEGACY_EQUATION_EVIDENCE` 和 `DSH_DOCUMENT_LEGACY_PICTURE_EVIDENCE` 指定含样本 SHA-256 的公式和图片证据 JSON。
