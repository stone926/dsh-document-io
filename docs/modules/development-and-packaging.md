# 开发验证与发布边界

## 配置和依赖的事实来源

- [package.json](../../package.json)：Node 包、宿主 peers、grid 依赖、电子书依赖兼容范围和发布白名单。
- [config.ts](../../src/config.ts) 的 `Config` 与 `DEFAULT_CONFIG`：宿主可配置字段及其默认值，adapter 上限默认取自同一对象；[document-service.ts](../../src/document-service.ts) 的 `DEFAULTS`：服务内部默认；宿主 grid 默认直接引用 `GRID_DEFAULTS`，边界和单位见 [表格模块](workbooks-and-grids.md)。
- [pyproject.toml](../../worker/pyproject.toml)、[uv.lock](../../worker/uv.lock)：Python 项目和冻结的依赖版本。
- [cli.ts](../../src/cli.ts) 与 [setup-manager.ts](../../src/setup-manager.ts)：setup/status/doctor 共用初始化核心；[setup.py](../../scripts/setup.py) 输出迁移说明。详见 [初始化与 CLI](initialization.md)。
- [doctor.ts](../../src/doctor.ts) 分别检查 Node PDFium 的 `pdfText` 和 `pdfRender`，以及结构和工作簿依赖、Kit 能力和合成自检。未准备 Python 时仍执行 Node 检查，并报告 Python 设置状态。共享 provider 的挂载状态由目标宿主确认。

## TypeScript 与构建产物

Node 源码位于 `src/**/*.ts`，编译设置见 [tsconfig.json](../../tsconfig.json)：`strict`、`noUncheckedIndexedAccess`、ES2022、NodeNext ESM、类型声明和 `noEmitOnError`。源码使用 `.js` import 后缀，输出后可由 Node 直接解析。运行入口为 `dist/index.js`，公开类型入口为 `dist/index.d.ts`。

[build.mjs](../../scripts/build.mjs) 提供 `build:dev` 和 `build:prod`。开发构建由 tsc 生成模块化 ESM、声明、source map 和 JSON 合同到 `dist/`；`dev` 同时监听 TypeScript 与 JSON 合同。生产构建先做严格检查及声明生成，再以锁定的 esbuild 0.28.2 合并、压缩 Host 与 CLI，保留函数/类名及协议字段，第三方包保持 external。`build` 是生产构建别名。

生产包根为 `.local/production/package`，包含 `dist/index.js`、`dist/cli.js`、`dist/setup-remote.js`、`dist/client.js`、`dist/ebook-worker.js`、`dist/xlsx-worker.js`、`dist/word-worker.js`、`dist/pdf-worker.js`、声明闭包、JSON 合同及 Python worker 资源。包管理器通过锁定的 `@embedpdf/engine-runtime` 安装插件使用的 PDFium 运行时及平台资产。`@deepseek-ai/dsh-office-kit` 是可选宿主 peer，其运行时由共享服务管理。生产构建只清理自己的暂存目录，开发 `dist` 独立保留。`package-root.ts` 以入口所在的 `dist/` 定位包根，schema 与 worker 由包根定位，doctor 在临时目录生成工作簿。源码与暂存 manifest 分离，暂存 manifest 不含开发依赖、构建脚本或 `docioBuild` 元数据；`bin.docio` 指向 CLI。

`build-manifest.json` 记录生产模式、Node/tsc/esbuild 版本、两份依赖锁 SHA-256、文件大小/哈希、external 声明、锁定 host peers 和 bundle outputs。构建检查 metafile 的输入均来自 `src/`、输出 external 均有声明。source map 含 sourcesContent，单独保存在 `maps/`；map 和 metafile 随发布档案归档，默认不进入 tarball。构建的目录锁阻止重叠写入；输出路径和删除目标检查拒绝 symlink/junction。

领域类型分别在 `service-types.ts`、`worker-types.ts`、`office-types.ts`、`grid-types.ts` 和 `resource-types.ts` 中维护。原生 provider、JSON 与 worker 协议的运行时验证继续保留；类型检查不能证明外部内容已通过验证。

## 验证入口

在仓库根执行 `npm ci --ignore-scripts` 安装锁定的生产依赖、宿主 peers 和开发依赖。Node 测试导入 `dist`，覆盖宿主实际加载的构建产物。语料审计还会核对实际宿主版本和锁定的生产依赖版本。

| 命令 | 执行内容 |
|---|---|
| `npm run lint:comments` | 检查插件源码和配置中的注释及 Python 文档字符串 |
| `npm run test:comments` | 测试注释检查的文件范围、语法解析和保留项匹配 |
| `npm run typecheck` | 严格源码检查及 `test/types` 领域合同编译检查；错误 variant 用 `@ts-expect-error` 保证不能混用 |
| `npm run build` / `build:prod` | 生成独立生产暂存包与可审计清单 |
| `npm run build:dev` | 模块化编译 ESM/声明/source map 并复制 JSON schema |
| `npm run test:build` | 独立 checkout 无旧 dist 构建、external/map/资源审计与目录边界回归 |
| `npm test` | 先构建，再运行 Node 测试 |
| `npm run test:unit` | 重建开发 `dist` 后运行 Node 测试 |
| `npm run test:python` | 使用 `DSH_DOCUMENT_PYTHON`，否则通过冻结的 uv 开发环境运行 worker 测试 |
| `npm run test:package -- <tgz>` | 验收指定 tarball；无参数时从生产暂存包创建候选。仓库外安装并检查公开入口、Host 工具、doctor、声明与 provider 共存，证据绑定 tarball SHA-256 |
| `npm run test:install -- <tgz>` | 验证发布 tarball 能在隔离 DSH profile 中安装 |
| `npm run check` | 注释检查及其回归测试、typecheck、Node 构建/测试及 package 检查 |

注释检查扫描 Git 工作树中跟踪和未忽略的插件文件，覆盖 UTF-8 编码的 JavaScript、TypeScript、Python、PowerShell、JSON、JSONC、YAML、TOML、`uv.lock`、`.gitignore` 和 `.npmignore`。语法解析区分字符串、正则及配置字面量中的符号，Python AST 识别模块、类和函数的文档字符串。两个注释命令使用 Git、Python 3.12 以上版本和 PowerShell。`DSH_DOCUMENT_PYTHON` 可指定 Python 解释器，Windows 可回退到系统自带的 Windows PowerShell。

保留清单按插件相对路径、注释原文及其前后最近的非空文本逐条匹配解释器指令、编译器指令和第三方归属说明。未匹配、重复或已失效的条目会令检查失败。Windows CI 对已有保留清单的 PR 目标提交比较路径和原文，拒绝扩充条目。[保留清单](../../scripts/comment-lint-baseline.json)

Python 套件中的 Word 包集成用例以合成 DOCX 驱动已编译的 TS 读取线程，用 Node 解释 OMML 和 EQ，通过运行 pytest 的解释器处理嵌入 OLE 对象；断言分别检查行式图和按定位重建的 XML。

`test:package` 的 `DSH_DOCUMENT_TEST_NPM_CACHE` 可指定复用下载缓存。安装仍在仓库外新建空 consumer，npm 校验缓存 tarball 的完整性。默认使用测试私有缓存。安装后的宿主冒烟在没有 Python binding 时执行 PDF 读取、EPUB 读取与导出、包含公式的 DOCX 读取与文本导出，并验证 OLE 和 Pillow 图片预览的初始化错误，覆盖单独打包的 Node 后端与公开输出 schema。安装验收也从 consumer 启动包内 Word 线程，以含 Symbol 字符的 DOCX 检查模块寻址、字表、正文及其源图摘要。

| 范围 | 代表测试 |
|---|---|
| PDF 原生整篇、页标记、投影及物理页像素 | `pdf-document-reading.test.js`、`pdfium-public-reading.test.js` |
| host/schema/回放/子 agent | `adapter.test.js`、`host-contract.test.js` |
| journal/缓存/取消 | `resources-v4.test.js`、`service.test.js`、`supervisor.test.js` |
| 表格与值 | `grid.test.js`、`worker/tests/test_workbook.py` |
| 页映射、inline、图像 | `worker/tests/test_page_results.py`、`picture-resources.test.js` |
| Office/native 边界 | `office*.test.js`、`real-office.test.js`、`container-preparation.test.js` |

真实集成使用 `DSH_DOCUMENT_PYTHON`、`DSH_DOCUMENT_TEST_FIXTURES`；Office/range 测试还需相应显式开关，参见测试文件。`generate-fixtures.py`、`generate-office-range.py` 生成合成样本。Office 用例默认在系统临时目录下创建独立子目录，也可通过 `DSH_DOCUMENT_TEST_TEMP_ROOT` 指定 Node、Python 和原生引擎均可写入的私有根目录。Windows 遇到完整性或访问失败时，错误信息给出临时路径和终端运行建议。[原生测试目录](../../test/native-office-scratch.js)

在本机运行 Office provider 集成前，执行 `uv sync --project worker --frozen --group dev` 和 `npm run build:dev`。用 `DSH_DOCUMENT_PYTHON` 指向冻结环境中的解释器，并用 `DSH_DOCUMENT_RANGE_REAL=1` 开启区域图测试。在受支持的 Windows 宿主设置 `DSH_DOCUMENT_OFFICE_REAL=1` 后运行 `node --test test/real-office.test.js test/office-range.test.js`。PDF 文本与页图可单独运行 `node --test test/pdfium-public-reading.test.js`。

缺前置条件出现 skip，不等于能力通过。模拟 worker、真实 parser、实际 DSH registry、模型 adapter 捕获、外部模型答题和 live UI 是不同证据层；报告应写清选择范围、代码版本和跳过项。

Windows CI 检查固定 DSH peers 的兼容性、注释、类型、构建、单元和包测试。Ubuntu Python job 使用冻结的 uv 开发环境。手动 `run_real_backends` 在 Ubuntu 执行无 Python 绑定的 PDFium 文字和页图测试，并在 Windows 和 Linux 通过固定版本的 DSH Office provider 验证区域图。后端测试使用合成样本和 JUnit 执行状态核验。[CI 工作流](../../.github/workflows/check.yml)

## 打包与安装

发布白名单包含 `dist` 的 JavaScript/声明/schema、Python worker 与依赖锁、setup 脚本与公开 CLI、bundle patch、README 和 license。`src`、测试、开发文档、构建脚本、模型、环境、私有配置与生成报告均不进入 tarball。打包检查验证实际文件清单，而非仅凭 `files` 配置推断。

从干净的源码提交运行 `npm run release -- pack` 构建和检查包，并记录完整 Git commit、包版本及包的完整性。使用同一 tarball 在目标 DSH profile 安装，并保留给后续包发布。[发布步骤](../release.md)

## 语料审计

[audit-documents.mjs](../../test/audit-documents.mjs)、[manual-documents.mjs](../../test/manual-documents.mjs)、[audit-contracts.js](../../test/audit-contracts.js) 用于显式指定的本机样本。

runner 经宿主 `Config` 解析默认值，复读根 URI 验证 canonical value 相同，并分别抽查返回的 native/IR/source-map/figure metadata/embedded image/page image 引用。`--smoke` 限定首窗/一次续读和 PDF 第一页导出；完整 runner 也有续读上限和无进展保护。审计保存操作摘要、选择、代码/来源/产物 hash，不把正文塞进统计。私有样本、完整输出和会话/附件数据不得写入本开发文档或 package fixture。

安装包语料模式通过 `npm run test:corpus -- --mode installed --tarball <tgz> --home <prepared-dsh-home> --profile <prepared-profile> --input <corpus> --workspace <workspace> --output <audit-directory>` 在仓库外安装指定字节，经公开 apply 注册 Host read/export 工具。runner 从模拟 Host boot 上下文提供 `dshHomePath` 和 `pluginPackages.resolution`，使用显式选择的已准备 profile binding；安装模式拒绝 `--python`，也不以同名环境变量覆盖绑定。审计记录 home/profile，resume 要求选择保持一致。runner 直接使用绑定的隔离环境。

开发模式使用模块级诊断，证据标记为 development，不能替代发布包验收。安装模式不借用私有 inspect 模块，其审计范围受公开工具合同限制。GUI 安装/启用旅程、隔离初始化服务与来源探测分别验收，构建和安装 smoke 不提供这些验证。

开发模式先运行 `npm run build:dev`，再运行 `npm run test:corpus -- --input <corpus> --workspace <workspace> --output <audit-directory> --python <interpreter>`。运行器使用本机 DSH `0.2.2-rc.5`，也可通过 `DSH_RUNTIME_ROOT` 指向其安装目录。

可选私有回归样本使用 `DSH_DOCUMENT_CORPUS` 指定含格式子目录的数据集，使用 `DSH_DOCUMENT_EBOOK_SAMPLES` 指定 Alice 电子书样本目录。二进制 Word 回归可用 `DSH_DOCUMENT_LEGACY_EQUATION_EVIDENCE` 和 `DSH_DOCUMENT_LEGACY_PICTURE_EVIDENCE` 指定含样本 SHA-256 的公式和图片证据 JSON。
