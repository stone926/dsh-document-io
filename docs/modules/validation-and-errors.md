# 输入校验与错误语义

| 职责 | 主要源码 | 代表测试 |
| --- | --- | --- |
| 核心错误、内存耗尽与 Office 错误分类 | [errors.ts](../../src/errors.ts)、[office-errors.ts](../../src/office-errors.ts)、[legacy-office-errors.ts](../../src/legacy-office-errors.ts)、[ebook-worker-failure.ts](../../src/ebook-worker-failure.ts) | [office-errors.test.js](../../test/office-errors.test.js)、[ebook-worker-failure.test.js](../../test/ebook-worker-failure.test.js) |
| 宿主错误归一、单行转义与恢复提示 | [host/errors.ts](../../src/host/errors.ts)、[presentation/error.ts](../../src/presentation/error.ts)、[presentation/escape.ts](../../src/presentation/escape.ts) | [host-errors.test.js](../../test/host-errors.test.js)、[presentation-escape.test.js](../../test/presentation-escape.test.js) |
| 容器探测与 Worker 产物协议校验 | [cfb-directory.ts](../../src/cfb-directory.ts)、[validate-result.ts](../../src/validate-result.ts)、[decoded-structure.ts](../../src/decoded-structure.ts)、[contracts.ts](../../src/contracts.ts) | [cfb-directory.test.js](../../test/cfb-directory.test.js)、[container-preparation.test.js](../../test/container-preparation.test.js) |

## 校验层次

| 层 | 源码入口 | 负责什么 |
|---|---|---|
| 模型参数/来源 | [host/read-tool.ts](../../src/host/read-tool.ts)、[host/image-tool.ts](../../src/host/image-tool.ts)、[host/export-tool.ts](../../src/host/export-tool.ts)、[host/source.ts](../../src/host/source.ts)、[host/mutation-guard.ts](../../src/host/mutation-guard.ts)、[selection.ts](../../src/selection.ts) | 类型、组合、范围和 provider 访问；docio 修改拒绝 |
| 资源/存储 | [resource-uri.ts](../../src/resource-uri.ts)、[resource-registry.ts](../../src/resource-registry.ts)、[cache.ts](../../src/cache.ts)、[paths.ts](../../src/paths.ts) | 原始 URI 白名单、登记、identity/hash、路径包含关系、真实目录和大小 |
| worker 输入 | [office-worker.ts](../../src/office-worker.ts)、[node-worker-server.ts](../../src/node-worker-server.ts) | 私有路径、签名/格式、ZIP/CFB 元数据、必要结构与资源预算 |
| worker 输出 | [validate-result.ts](../../src/validate-result.ts) | 元数据、页号、文本/索引一致性、JSON 和 PNG 形状/预算 |
| 原生图片 | [pptx-pictures.ts](../../src/pptx-pictures.ts)、[office-static-image.ts](../../src/office-static-image.ts) | raster 解码、像素限制与可证明坐标 |

`validateResult` 对结构化解析返回它为校验而解码的 `document.json` 结构与图片条目数。`DocumentService.derive` 把这份结构按产物字节缓冲区登记到 [decoded-structure.ts](../../src/decoded-structure.ts)，同一缓冲区的阅读投影取走它而不再解码一次；投影会在结构上写入标注，所以一份结构只交出一次，并入同一次解析的其他调用方与缓存命中各自解码。工作簿重算直接使用 `validateResult` 返回的结构。

Office 输入不做内容安全判定。OLE、控件、宏与外部资源不构成 docio 拒读或拒绝渲染的条件；引擎处理只读来源快照。容器识别与实际解析、ZIP/XML 资源预算、源版本、访问权限和取消检查分别约束对应操作。结构解析或渲染失败保留错误原因、原始来源和可用的其他表示。

路径先验证再规范化：docio URI 不使用查询参数，拒绝百分号、fragment、userinfo/port、反斜线、空段和点段；登记路由不直接拼成可读任意文件的路径。XLSX 显式重算由 `recalculated/` 资源路由触发。原生文件名不套用 docio 的字符串改写规则。

## 旧格式检查

原生文档入口先按内容选择格式：PDF 签名、OOXML 的 OPC 主关系/内容类型、CFB 主流决定实际解析器；文件扩展名只是初始提示。`.doc` 内为 DOCX 时直接读取原 OOXML，不经过 DOC 归一化；声明格式与实际格式不同时正文返回信息提示。资源保存实际格式和原始路径，原件导出保留逐字节内容。格式探测只读取容器元数据，不执行 Office，也不代替后续内容检查。探测在宿主进程完成：`DocumentService.contentFormat` 依次识别 PDF 签名、ZIP 包主部件、电子书容器和复合文件；[cfb-directory.ts](../../src/cfb-directory.ts) 读取复合文件的头部、扇区分配表和目录流，按根存储下的主流名称（`WordDocument`、`Workbook`/`Book`、`PowerPoint Document`，不区分大小写）判定 DOC、XLS、PPT；目录无法读取时为 `DOCUMENT_CORRUPT`，只有加密流时为 `DOCUMENT_ENCRYPTED`，主流不唯一时为 `DOCUMENT_TYPE_MISMATCH`，流与存储总数超过 `maxArchiveEntries` 时为 `DOCUMENT_TOO_LARGE`。由内容判定的格式按来源摘要保留在服务内，同一内容的后续调用不再读取快照做探测。

宿主用快照的前八个字节识别 CFB 签名，再按文件偏移读取分配表和目录。子进程校验各个流的字节边界。可恢复的非零 header CLSID 等问题记录为显式 warning，不阻断可读正文。DOC 原始盘点、归一化报告和阅读视图保留这些诊断。

- [legacy-container.ts](../../src/legacy-container.ts)：证明 FAT/DIFAT/MiniFAT、目录和 stream 分配关系；仅在满足条件时给转换副本补齐不属于有效 stream 的尾部 padding，原件不变。
- [legacy-ppt.ts](../../src/legacy-ppt.ts)：检查 live persist/slide 顺序等结构，为旧 PPT 映射提供依据。live slide 数超过 `maxDocumentPages` 时按源顺序记录前 N 张，`pageMapping` 标为 `truncated` 并给出 `liveSlideCount`、`truncatedSlideCount` 与 `knownLosses` 告警；被省略的 slide 引用仍做结构校验但不读取其 persist 记录与隐藏态。
- [legacy-ppt.ts](../../src/legacy-ppt.ts)：旧 PPT 的检查遍历 `PowerPoint Document` 流的记录，核对每个记录头与长度落在其所属容器之内，记录版本为 0xF 的记录按容器递归；`RT_RoundTripCustomTableStyles12Atom`（0x0428）的记录体是 OOXML 包，两种记录版本下都按原子记录处理（`PPT_PACKAGE_ATOMS`）。
- [pdf-native-extraction.ts](../../src/pdf-native-extraction.ts) 对 PDF 全文应用 `maxDocumentPages`，并校验显式单页在文档物理页范围内。[pptx-package.ts](../../src/pptx-package.ts) 根据幻灯片目录和阅读页数预算确定可读前缀。PPTX 超出预算时按来源顺序记录前缀，并报告 `liveSlideCount`、`truncatedSlideCount` 与 `pageMapping=truncated`。

DOC 容器检查提取 WordDocument 主流标识与加密状态，XLS/PPT 保留必要的记录界限、加密和源页序信息。文档内容的可解释性由实际解析器与渲染引擎决定。DOC 归一化失败时仍可使用原始主 story 文本兜底，失败原因显示在阅读投影中，未恢复的结构与对象保留诊断位置。

## 错误与恢复

[errors.ts](../../src/errors.ts) 传递 code、stage、retryable/details；[office-errors.ts](../../src/office-errors.ts) 将已知 native 诊断映射为受控说明，未知 native 文本不直接外泄。

电子书 worker 线程的 `error` 事件使用固定句子 `Electronic book worker failed.` / `Electronic book image worker failed.`，事件对象保存在不可枚举的 `cause`。[ebook-worker-failure.ts](../../src/ebook-worker-failure.ts) 的 `failurePayload` 生成 worker 线程回传的失败：`DocumentError` 保留 code、句子和 details；其他异常按操作使用固定句子——解析为 `DOCUMENT_CORRUPT` 与 `Electronic book parsing failed.`，图片归一化为 `DOCUMENT_RENDER_FAILED` 与 `Electronic book image rendering failed.`——异常名与文本（至多 512 个字符）保存在 `details.exception`。解析与图片两条路径的主线程都把回传的 details 交给 `DocumentError`。

[worker-supervisor.ts](../../src/worker-supervisor.ts) 只在子进程回传的错误 message 是不超过 300 个字符、不含控制字符（C0、DEL、C1、U+2028/2029）的非空单行时把它用作句子；否则句子为 `Document worker reported a failure.`，原字符串保存在 `details.workerMessage`。code、stage、retryable 与其余字段照常传递。

结构化阅读解析与 PDF 原生文本提取只把描述来源本身的失败记录到资源状态：`errors.ts` 的 `isSourceFailure` 列出这些 code（损坏、加密、类型不符、格式不支持、超出预算、解析或输出协议失败、页号与参数错误）。超时、容量、后端不可用、存储不可用和 worker 崩溃不记录，下一次读取重新解析。reason 为 `memory-exhausted` 的 `DOCUMENT_TOO_LARGE` 表示 文档进程 内存分配失败。`isSourceFailure(code, reason)` 对它返回 false，错误标为可重试，状态里早先留下的这类记录在读取时被忽略。结构化阅读的记录带有服务配置的摘要，配置改变后同一来源重新解析；PDF 的记录只对冻结 URI 重放，原文件路径每次重新提取。捕获值没有字符串 code 时保存 code `DOCUMENT_PARSE_FAILED` 与固定句子 `Document parsing failed unexpectedly.`。PDF 路径对非对象的抛出值同样保存这条固定记录，并原样重新抛出该值。Word 路径记录的失败在捕获值没有字符串 code 时使用固定句子：DOC 归一化为 `DOCUMENT_CONVERSION_FAILED` 与 `Document normalization failed unexpectedly.`，文档布局为 `DOCUMENT_RENDER_FAILED` 与 `Document layout rendering failed unexpectedly.`，布局页文本提取为 `DOCUMENT_PARSE_FAILED` 与 `Document parsing failed unexpectedly.`；`layout/recovery.txt`、`diagnostics.txt` 和布局页阅读正文打印的是这些记录。

Word 字段预处理把 `memory-exhausted` 原样传回调用方，不启动归一化或原始二进制兜底；字段证据本身超过配置预算时，原件仍可归一化。Word 读取线程超过 V8 托管堆上限则报告 `DOCUMENT_TOO_LARGE`；该上限不等于整个进程的 RSS 上限。

版本化资源 URI 选择已登记的内容版本；来源校验失败时，`DocumentResources` 抛 `DOCUMENT_RESOURCE_SOURCE_CHANGED`，`retryClass` 为 `changed-request`。历史版本读取使用已保存的叶内容和行号。有关来源绑定与版本路径，见 [资源与固定窗口阅读](resources-and-reading.md)。

`DocumentService.track` 把引擎拒绝分配的失败（字符串、缓冲区或数组长度超限，调用栈溢出）映射为 `DOCUMENT_TOO_LARGE`，句子为 `The selected content is too large to assemble in memory as one result.`，reason 为 `result-allocation-failed`；其他 `RangeError` 映射为 `DOCUMENT_INTERNAL`，reason 为 `internal-range-error`。原错误保存在 `cause`。

核心模块的 `INVALID_ARGS` 句子（`export-options.ts` 的导出选项校验、`document-service.ts` 的图片选择校验）与适配层同为小写开头、不带句末标点，组合后的 `invalid arguments: <原因>` 形式一致。宿主适配层自己构造的 `FS_*` 消息中的显示路径经过 `escapeLine`，路径中的换行不会产生多行消息。

[resource-registry.ts](../../src/resource-registry.ts) 对没有登记记录的 docio 文档别名抛 `DOCUMENT_RESOURCE_NOT_FOUND`（reason `alias-not-registered`，句子 `No document is registered under this docio alias in this workspace; read the original file path first.`）。`DocumentResources.bind` 带资源 URI 绑定 Word 来源时，别名记录缺失或登记已过期时由来源重建阅读，并在新别名上重试同一路由；其他格式原样抛出该错误。PDF 解析失败附带的 recovery 调用在 `DOCUMENT_PAGE_OUT_OF_RANGE`、`DOCUMENT_INVALID_ARGUMENT` 与 `DOCUMENT_TYPE_MISMATCH` 时为空。

Office 转换目录上的文件系统错误单独归类：`EBUSY`、`EAGAIN`、`EMFILE`、`ENFILE`、`ETIMEDOUT` 映射为可重试的 `DOCUMENT_BUSY`，`ENOSPC`、`EDQUOT`、`EACCES`、`EPERM`、`EROFS`、`EIO` 映射为 `DOCUMENT_STORAGE_UNAVAILABLE`，诊断 slug 为 `io-<code>`。未归类的后端失败句子为 `The Office backend failed without a classified reason; a retry succeeds only if the failure was transient. Its diagnostics are withheld because they can contain paths or document text.`。Office 错误的 `details.backendExitCode` 仅保留后端显式提供的有界整数；固定 Writer 存储失败 `0x507` 映射为 `backendSubcode` 和 `office-store-io-access-failed` 诊断。原始错误保存在不可枚举的 `cause` 中，错误 JSON 不携带原始 stderr 或路径。当前 Kit 0.2.3 的 ConversionError 仅公开 code/message/cause；未提供的退出码保持缺省。Word 包的 XML 字节、节点、深度、展开量和输入预算错误在说明中给出 actual/limit 与单位；artifact 和归一化输入预算也记录结构化 actual/limit/unit。

### 宿主错误出口

错误通过宿主 exception 通道返回，不是成功值的另一分支；宿主把 `error.message` 加上 `Error: ` 前缀交给模型。[host/errors.ts](../../src/host/errors.ts) 的 `toHostError` 是文档工具调用抛出值的统一出口：

| 捕获到的值 | 返回的错误 |
|---|---|
| `HostDocumentError` | 原对象 |
| `AbortError`，或非 `FsError` 的 `FS_ABORTED` | `FsError(FS_ABORTED)` |
| `DOCUMENT_OFFSET_OUT_OF_RANGE` | `FsError(FS_NOT_FOUND)`，句子取自服务错误并处理为有界单行，截断点不落在转义序列中间 |
| 带 `DOCUMENT_*` 或 `INVALID_ARGS` code 的错误 | `HostDocumentError`，保留 code、stage、retryable、backend、reason、诊断 slug、residualPath 与 details，原错误为 `cause` |
| 其他 code 的 `HarnessError`（含 `FsError`）实例，以及带 `FS_*` code 的 Error | 原对象，保留宿主原生措辞 |
| 其余任何值（合同断言的 `TypeError`、`SyntaxError`、Node 原始错误、非 Error 值） | `HostDocumentError('DOCUMENT_INTERNAL')`，句子为 `Document reading failed unexpectedly ({ErrorName}).`，原值为 `cause`，其消息不进入模型文本；`ErrorName` 仅在是字母开头的标识符时取自 `name`，否则为 `Error`；原值带字符串 `residualPath` 时 DTO 保留该路径，句子后接残留提示 |

read 的文档与 docio 分支（含 `view=image`）、`renderDocumentImage`、`read_image` 的文档分支和 export 的执行路径都经过 `toHostError`，read 对 docio 值的渲染合同断言失败同样经过它。普通文本与普通图片的委托调用保留 provider 自身的错误。

### 错误消息的组成

`HostDocumentError.message` 由 [presentation/error.ts](../../src/presentation/error.ts) 的纯函数 `composeErrorMessage` 生成：一个句子加至多一条提示，经 [presentation/escape.ts](../../src/presentation/escape.ts) 的 `escapeLine` 成为单个物理行，上限 600 个 code point。超长时截断句子并以 `…` 结尾，截断点不落在转义序列中间，提示保持完整。句子没有结束标点而后面有提示时补一个句点。`INVALID_ARGS` 的句子带 `invalid arguments: ` 前缀，与宿主原生参数错误同形。

提示按顺序取第一条适用项：

1. recovery 调用 ` Try read {JSON}.`：调用已通过 `safeRecovery` 校验，错误类别不是 `input`（参数与范围错误），并且至少有一个参数值与失败调用不同。`file_path` 与失败调用的路径参数比较，失败调用使用 provider 路径时还与它解析到的显示路径比较；`view=auto` 与缺省 view 等同。转义后超过 320 个 code point 的 recovery 提示不使用。
2. 重试：retryClass 为 `after-capacity` 或类别为 `busy` 时为 ` Retry the same call shortly.`；`DOCUMENT_TIMEOUT` 与 reason 为 `memory-exhausted` 的错误按失败调用解析到的格式取词：`document-formats.ts` 的 `narrowingSelectors` 给出能让该格式解析器少做工作的选择器（PDF 为 page，工作簿为 sheet 与 range），去掉失败调用已使用的选择器后还有剩余时为 ` Retry, or select a smaller part with <选择器>.`，否则（Word、演示文稿、电子书、docio URI、图片视图或格式未知）为 ` Retry the same call.`；`resume-with-cache` 且已提交单元数大于 0 时为 ` Retry the same call; {n} completed units are cached.`。
3. 用户操作：`requiresUserAction` 时为 ` Resolve the reported condition before retrying.`。
4. 以上都不适用时没有提示。

category、stage、reason、retryClass、requiresUserAction、progress、recovery、residualPath、诊断 slug由 `errorDiagnostic` 组成 DTO，保存在错误对象的 `diagnosticDTO`/`details` 上，错误对象另有 `stage/retryable/backend/reason/diagnostic` 属性；这些字段不写入 message。DTO 的形状由 [error-v5.schema.json](../../src/contracts/error-v5.schema.json) 描述，测试用宿主的 schema 校验器核对。

导出包发布失败且输出目录无法清空时，[host/export-files.ts](../../src/host/export-files.ts) 调用 `noteResidualExport(error, directory)`：错误句子后接 `An incomplete export remains in the output directory; choose a new directory for retry.`（由 `joinSentences` 连接，前一句没有结束标点时补句点），目录路径只保存在错误对象的 `residualPath` 与 DTO 的 `residualPath` 上。`HostDocumentError` 据此重新组成 message，仍受单行与 600 个 code point 的约束；其他 Error 的 message 原地追加该提示。

`escapeLine` 把 CRLF、CR、LF 写成 `\u000a`，把除 TAB 外的 C0、DEL、C1、双向控制符（U+061C、U+200E/F、U+202A–202E、U+2066–2069）、U+2028/2029、U+FFF9–FFFB、非首位的 U+FEFF 和孤立代理项写成 `\uXXXX`，把 U+E0000–E007F 写成 `\u{XXXXX}`；TAB 默认写成 `\u0009`，`keepTab` 时保留。`quote(s, cap)` 先按 code point 截断（截断时以 `…` 结尾并计入上限），再输出经 `escapeLine` 处理的 JSON 字符串字面量。`truncateEscaped(s, cap)` 截断已经过 `escapeLine` 的文本：结果以 `…` 结尾并计入上限，被截断的 `\uXXXX` 或 `\u{XXXXX}` 序列整体去掉；错误消息与 `toHostError` 的有界单行都使用它。

| retryClass | 调用方含义 |
|---|---|
| `none` | 原样重复没有已声明帮助 |
| `after-capacity` | 队列/容量恢复后可再试，不编造 ETA |
| `changed-request` | 改 page/range/表示，或使用提供的主要 recovery |
| `resume-with-cache` | 合同可表达缓存进展；不能因为存在这个枚举就声称所有错误支持恢复 |

PDF 原生 manifest 校验实际 artifact bytes/hash、严格 UTF-8/LF、完整页数与连续物理页号、每页唯一 generated marker、最终行范围、generated/source 分类、后端指纹、源版本和累计产物预算。半成品 index 或任意页失败不进入 ready。host 的 pageSpans 必须连续覆盖最后返回窗口；正文伪造同形 marker 不影响路由和所属页。

调用者取消保留 `FS_ABORTED` 语义，不返回迟到 partial。未建立 offset、源变化、旧 recipe/renderer 变化要给资源/输入错误；已识别 inline loss 则是正文中的 warning/marker，不能一概变成文件不可读。

worker 使用环境变量白名单。原生代码运行在当前进程的操作系统权限下。

测试入口：[host-errors.test.js](../../test/host-errors.test.js)、[presentation-escape.test.js](../../test/presentation-escape.test.js)、[office-errors.test.js](../../test/office-errors.test.js)、[container-preparation.test.js](../../test/container-preparation.test.js)、[worker/tests/](../../worker/tests/)。

文档窗口验证覆盖连续的正文行号、单元范围、版本标识、续读位置以及资源与来源身份。PDF 原生文字的精确页段须覆盖整个返回窗口。[返回值约束](../../src/contracts.ts)
