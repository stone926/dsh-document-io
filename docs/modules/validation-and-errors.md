# 输入校验与错误语义

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 核心错误、内存耗尽与 Office 错误分类 | [errors.ts](../../src/errors.ts)、[office-errors.ts](../../src/office/office-errors.ts)、[legacy-office-errors.ts](../../src/office/legacy-office-errors.ts)、[ebook-worker-failure.ts](../../src/ebook/ebook-worker-failure.ts) | [office-errors.test.js](../../test/office-errors.test.js)、[ebook-worker-failure.test.js](../../test/ebook-worker-failure.test.js) |
| 宿主错误归一、单行转义与恢复提示 | [host/errors.ts](../../src/host/errors.ts)、[presentation/error.ts](../../src/presentation/error.ts)、[presentation/escape.ts](../../src/presentation/escape.ts) | [host-errors.test.js](../../test/host-errors.test.js)、[presentation-escape.test.js](../../test/presentation-escape.test.js) |
| 容器探测与 Worker 产物协议校验 | [cfb-directory.ts](../../src/cfb/cfb-directory.ts)、[validate-result.ts](../../src/validate-result.ts)、[validate-pdf-result.ts](../../src/pdf/validate-pdf-result.ts)、[decoded-structure.ts](../../src/decoded-structure.ts)、[contracts.ts](../../src/contracts.ts) | [cfb-directory.test.js](../../test/cfb-directory.test.js)、[container-preparation.test.js](../../test/container-preparation.test.js) |

## 分层校验边界

| 层 | 主要入口 | 校验内容 |
| --- | --- | --- |
| 查询参数、语法与来源 | `host/query-args.ts`, `query/compile.ts`, `query/sources.ts`, `host/request.ts`, `host/source.ts`, `selection.ts`, `export-options.ts` | `query`/`resume` 互斥与字段、阶段顺序、工具能力、静态参数、正则与字符位置错误；来源展开与预算、来源授权、变更保护 |
| 资源与存储 | `resource-uri.ts`, `resource-registry.ts`, `cache.ts`, `paths.ts` | URI 语法白名单、摘要校验、路径包含关系与 symlink 拒绝 |
| 容器探测 | `document-service.ts`, `cfb/cfb-directory.ts`, `xlsx/xlsx-package.ts`, `ebook/ebook-format.ts` | PDF 签名、OOXML OPC 主关系、电子书容器、CFB 主流名称（扩展名仅为初始提示） |
| Worker 产物 | `validate-result.ts`, `decoded-structure.ts` | 元数据、页号、行长与编码、摘要与产物总预算；校验解码出的结构可一次性转交投影避免重复解析 |

- 查询错误在 [host/query-args.ts](../../src/host/query-args.ts) 的 `toQueryHostError` 中归一：`QuerySyntaxError`（含阶段与参数校验）转换为带 UTF-16 字符范围与附近片段的 `HostDocumentError('INVALID_ARGS')`；`QuerySourceError` 中字面路径不存在为 `DOCUMENT_SOURCE_NOT_FOUND`，其余为 `INVALID_ARGS`，消息带来源词范围。查询编译、静态校验与来源展开先于文档读取；`read` 的绑定后单分支失败成为组 `error`，`read_image` 与 `export` 整批拒绝。
- Office 输入仅检查容器有效性、权限、取消与资源预算，不因宏/OLE/外部关系做内容安全拒读。
- 进程内存分配失败（`memory-exhausted`、`result-allocation-failed`）与文档容量超限分开归类，标为可重试且不写入持久化来源失败记录。

PDF 行映射校验从物理行重放字符恢复、拼接、行内样式与折行，对照实际阅读行。合并范围的页内顺序、连接符、来源编号与使用次数一并校验。CFF 字形证据校验来源码、程序标识、摘要、GID 和字形名对应的公开字符。[行映射](../../src/pdf/validate-pdf-result.ts) · [声明证据](../../src/pdf/pdf-declaration-validation.ts)

`TrueTypeEncoding` 校验 WinAnsi 码值、原生与逻辑区间、嵌入状态、程序摘要、逐码 GID 和恢复模式。`EmphasisMark` 校验单字符绘制证据、正文锚点、两组墨迹框、基线间距以及冲突替代文字的对象路径和绘制范围。逐页修复数和着重号摘要从声明重建，分别与原始数据及诊断文件核对。折行连字符依据原始占位符和对应偏移验证，未决字形记录保留 PDFium 原值。

## 失败持久化与错误归一化

- **来源失败持久化**：`errors.ts` 的 `isSourceFailure` 决定哪些错误记入资源状态（损坏、加密、类型不符、超预算、解析/协议失败等）；超时、队列忙、后端/存储不可用、Worker 崩溃与内存耗尽不持久化，下次读取重试。
- **Worker 错误过滤**：`worker-supervisor.ts` 仅采纳符合单行、无控制字符且 `<= 300` 字符的 Worker 消息；Office 后端仅映射已知分类与子码，原始 stderr 留在不可枚举 `cause` 中不外泄。
- **宿主出口（`host/errors.ts`）**：
  - `AbortError` / `FS_ABORTED` → `FsError('FS_ABORTED')`
  - `DOCUMENT_OFFSET_OUT_OF_RANGE` → `FsError('FS_NOT_FOUND')`
  - `DOCUMENT_*` / `INVALID_ARGS` / `MODEL_DOES_NOT_SUPPORT_IMAGES` → `HostDocumentError`（保留 `diagnosticDTO`、`retryClass`、`recovery`、`residualPath` 等结构化字段）
  - 宿主原生 `HarnessError` / `FS_*` → 原样透传
  - 其余异常 → `HostDocumentError('DOCUMENT_INTERNAL')`
- [presentation/error.ts](../../src/presentation/error.ts) 将宿主错误投影为最多 600 个码点的单行消息。`escapeLine` 与 `truncateEscaped` 保持转义单元完整。主体后按恢复调用、重试建议、用户操作的优先顺序选取一条提示。[diagnostic-text.ts](../../src/diagnostic-text.ts) 为参数错误选择一份完整的 `Try read` 或 `Try export` JSON，过长时给出操作说明。图像请求指向插图文字资源时优先定位对应图片。导出残留提示的路径保存在 `residualPath`。
- [office-image-recovery.ts](../../src/office/office-image-recovery.ts) 在幻灯片和工作簿的模型版面请求遇到后端不可用、超时、转换或渲染失败、页映射不可用或容器尾部无法验证时，给出当前源版本的 `read` 提示。幻灯片保留页选择，单个工作表区域保留 `range`，工作簿打印页对应原生工作簿入口。Word 布局失败指向同一版本的 `layout/recovery.txt`。共享渲染任务的各个请求分别生成恢复地址。
