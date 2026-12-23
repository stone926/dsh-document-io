# 开发验证与发布边界

## 源码导航

| 关注点 | 入口 |
| --- | --- |
| 配置单一真理源 | [src/config.ts](../../src/config.ts)（`Config`、`DEFAULT_CONFIG`、`resolveConfig`、`resolveWorkerHeapMb`） |
| 构建与发布脚本 | [scripts/build.mjs](../../scripts/build.mjs)、[scripts/release.mjs](../../scripts/release.mjs)、[package.json](../../package.json) |
| 测试运行器与共享夹具 | [scripts/test-runner.mjs](../../scripts/test-runner.mjs)、[scripts/test-job-reporter.mjs](../../scripts/test-job-reporter.mjs)、[test/helpers/worker-pool.js](../../test/helpers/worker-pool.js) |
| 注释与打包验收 | [scripts/test-package.mjs](../../scripts/test-package.mjs)、[scripts/test-release-install.mjs](../../scripts/test-release-install.mjs) |
| 语料审计与CI | [test/audit-documents.mjs](../../test/audit-documents.mjs)、[test/manual-documents.mjs](../../test/manual-documents.mjs)、[test/audit-contracts.js](../../test/audit-contracts.js)、[.github/workflows/check.yml](../../.github/workflows/check.yml)、[.github/workflows/release.yml](../../.github/workflows/release.yml) |

## 构建与打包边界

- 源码位于 `src/**/*.ts`（`strict`、`noUncheckedIndexedAccess`、ES2022、NodeNext ESM，源码 import 使用 `.js` 后缀）。
- `build:dev` 通过单次 `tsc`（依赖 `tsconfig.json` 的 `noEmitOnError: true`）输出模块化 ESM 与声明，并并行复制 JSON 合同、`src/assets` 与打包浏览器入口到 `dist/`。
- 开发与生产构建通过 esbuild 将 [client/index.ts](../../src/client/index.ts) 打包为 `dist/client.js`，通过 `exports["./client"]` 和 `dsh.client` 登记为 Web 模块。DSH 的浏览器模块加载器提供 React，开发监听模式同步重建浏览器模块。
- `build` / `build:prod` 输出独立生产包到 `.local/production/package`（esbuild 以 ESM 代码分割打包 Host 及 5 个 Worker，公共模块提取到 `dist/chunks/`，第三方依赖保持 external，附 `build-manifest.json`）；source map 与 metafile 保存在 `maps/` 中，不打入发布 tarball。

## 跨平台验证

- [check.yml](../../.github/workflows/check.yml) 在 Windows、Ubuntu 和 macOS 的 x64、ARM64 环境中分别使用 Node 22、24、26 验证类型、构建、单元测试和安装包。每个作业核对 Node 主版本、运行器架构和 Node 架构。Ubuntu x64 的 Node 24 作业生成生产包体积摘要，另有独立的 PDFium 读图和文本测试。
- 手动触发并启用 `run_real_backends` 时，原生 OfficeKit 测试使用与常规检查相同的矩阵，覆盖 DOC、XLS、PPT 原生读取、工作表区域渲染和宿主工具调用。每个组合单独上传 JUnit 报告。
- 宿主测试和原生 OfficeKit 测试使用 [workspace-temporary.js](../../test/workspace-temporary.js) 清理临时目录。递归删除遇到可重试的文件系统错误时，Node 最多重试 3 次，最终失败会传递给测试运行器。
- [scripts/test-runner.mjs](../../scripts/test-runner.mjs) 负责多文件测试调度：对修改进程环境、注册模块钩子、使用 `t.mock` / 原型覆写或原生 Office 临时目录的测试文件分配独立进程；其余测试文件按 LPT 装箱划分到带 `--test-isolation=none` 的平衡分片进程中并行执行，并通过 [scripts/test-job-reporter.mjs](../../scripts/test-job-reporter.mjs) 汇总用例计数、失败堆栈与文件耗时（记录于 `.local/test-timings.json` 供后续调度使用）。显式传入自定义 `--test-reporter`、`--test-isolation`、`--test-shard` 或单文件目标时直接透传给 `node --test`。
- [test/helpers/worker-pool.js](../../test/helpers/worker-pool.js) 提供进程级懒初始化工作进程/线程池 `sharedWorkers` 与 `suiteConcurrency`，为每个用例在共享根目录下创建独立子工作区，保证 Worker 路径隔离的同时复用默认配置下的 PDFium、Office、Word、XLSX 与电子书后台实例。
- [test-package.mjs](../../scripts/test-package.mjs) 在系统临时目录的真实路径下建立隔离安装目录。原生模块位置、安装边界和清理范围共用这一物理路径。验收分别模拟 Sharp 包缺失和绑定缺失。后者临时移走原生绑定及可用的 WebAssembly 后备入口，检查文本读取和图像错误。npm 请求的超时为 20 秒，临时网络错误可重试一次。
- [supervisor.test.js](../../test/supervisor.test.js) 在子进程报告进程号后推进超时时钟，按空闲期限触发回收并等待停止操作完成。[pdfium-public-reading.test.js](../../test/pdfium-public-reading.test.js) 分别核对 PDFium 原生字符范围和文档 `ActualText` 声明的逻辑字符范围。

## 常用验证命令

| 命令 | 作用 |
| --- | --- |
| `npm run typecheck` | 严格类型检查及 `test/types` 领域合同编译检查 |
| `npm run build` / `npm run build:dev` / `npm run dev` | 生产构建 / 开发构建 / 监听构建 |
| `npm run test:build` | 从干净检出验证生产构建、external 与产物边界 |
| `npm test` / `npm run test:unit` | 构建开发模块并运行全部 `test/*.test.js` |
| `npm run test:fast` | 构建开发模块并仅运行无 Worker/宿主启动开销的纯单元测试 |
| `npm run test:profile` | 构建开发模块并运行全部测试，输出最慢作业与最慢文件耗时分布 |
| `npm run test:package -- [tgz]` | 仓库外空白环境安装 tarball，验收入口、声明、Host 工具与内置 Worker |
| `npm run test:install -- <tgz>` | 在隔离 DSH profile 中验证安装 |
| `npm run check` | 依次执行类型检查、构建检查、单元测试与打包验收 |
| `npm run release -- pack` | 从干净提交构建、验证并记录发布包清单与 SHA-256 |

## 可选真实后端与语料审计环境变量

- `DSH_DOCUMENT_TEST_FIXTURES`：指向 `node scripts/generate-fixtures.mjs <dir>` 生成的多格式夹具目录。
- `DSH_DOCUMENT_OFFICE_REAL=1` / `DSH_DOCUMENT_RANGE_REAL=1`：开启真实 Office 二进制转换与工作表区域图测试（临时目录可用 `DSH_DOCUMENT_TEST_TEMP_ROOT` 指定）。
- `DSH_DOCUMENT_CORPUS` / `DSH_DOCUMENT_EBOOK_SAMPLES` / `DSH_DOCUMENT_LEGACY_EQUATION_EVIDENCE` / `DSH_DOCUMENT_LEGACY_PICTURE_EVIDENCE`：私有语料与回归样本路径。
- `DSH_DOCUMENT_TEST_NPM_CACHE` / `DSH_RUNTIME_ROOT`：打包验收下载缓存与语料审计目标 DSH 运行时路径。
- 语料审计入口：`npm run test:corpus -- --input <corpus> --workspace <ws> --output <out>`（支持 `--mode installed --tarball <tgz>`、`--smoke`、`--only`、`--resume`）；审计报告仅保存摘要、哈希与指标，不复制文档正文。
