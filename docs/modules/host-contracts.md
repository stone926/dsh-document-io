# 宿主接入与工具合同

| 关注点 | 主要源码 | 代表测试 |
| --- | --- | --- |
| 入口与统一配置 | [index.ts](../../src/index.ts)、[config.ts](../../src/config.ts) | [config.test.js](../../test/config.test.js)、[types/host-config.ts](../../test/types/host-config.ts) |
| 作用域挂载、注册表与变更保护 | [host/mount.ts](../../src/host/mount.ts)、[tool-registry.ts](../../src/tool-registry.ts)、[fiber-lifecycle.ts](../../src/fiber-lifecycle.ts)、[host/mutation-guard.ts](../../src/host/mutation-guard.ts) | [adapter.test.js](../../test/adapter.test.js) |
| 工具入口、来源授权与错误处理 | [host/read-tool.ts](../../src/host/read-tool.ts)、[host/image-tool.ts](../../src/host/image-tool.ts)、[host/export-tool.ts](../../src/host/export-tool.ts)、[host/source.ts](../../src/host/source.ts)、[host/request.ts](../../src/host/request.ts)、[host/errors.ts](../../src/host/errors.ts) | [host-contract.test.js](../../test/host-contract.test.js)、[host-errors.test.js](../../test/host-errors.test.js) |
| 展示规划、文本/导航渲染与合同 | [presentation/](../../src/presentation/window.ts)、[resource-uri.ts](../../src/resource-uri.ts)、[contracts.ts](../../src/contracts.ts)、[contracts/](../../src/contracts/read-v5.schema.json) | [presentation-escape.test.js](../../test/presentation-escape.test.js)、[embedded-office-uri.test.js](../../test/embedded-office-uri.test.js) |

图片查看先从当前模型路由查询 `inputModalities`，再向附件服务的 `saveImage` 提交编码字节及实际 MIME。DSH 0.2.2-rc.5 的默认图片附件服务在代码中列出 PNG、JPEG、WebP、GIF，配置项控制输入和归一化预算。Word、电子书及其他文档的虚拟图像资源使用一致的 `image` 叶路径；识别到的旧式图像叶也解析到该资源。扩展名不限定资源字节的 MIME，原始 JPEG 等媒体在适用时保留源格式和字节。模型读取记录附件服务返回的 MIME、字节数和尺寸。显式 PNG 导出独立生成 PNG 文件。模型适配器按请求预算选择附件版本。

## 源码与职责

- [index.ts](../../src/index.ts)：`name`、`inject`、`apply`，创建 workspace 服务，并转出 `Config` 与 `mountAdapters`。
- [config.ts](../../src/config.ts)：`Config` schema、`DEFAULT_CONFIG`、`resolveConfig`、`resolveAdapterCaps` 与 `resolveWorkerHeapMb`。所有运行时配置字段（阅读窗口、输入/产物/视图体积、嵌入文档深度、图片渲染与尺寸、容器/XML/工作簿/表格、并发、worker 线程与堆内存、缓存与各类超时）都在 `Config` schema 中声明并附带描述与边界校验。
- [host/mount.ts](../../src/host/mount.ts)：`mountAdapters`，作用域注册、修改保护钩子、系统提示段和生命周期钩子。
- [host/source.ts](../../src/host/source.ts)：`resolveSource`、`resolveReadSource`、`assertSourceVersion`、调用总时限 `deadline`、session/workspace 取值和 docio 路径判定。
- [host/request.ts](../../src/host/request.ts)：工具参数类型 `ToolArgs`，以及参数对象形状、已声明参数名、路径和正整数参数校验。
- 宿主核对来源路径和版本，将已授权的文档交给读取服务，取得候选窗口后调用规划器并验证 v5 返回值。[读取入口](../../src/host/read-tool.ts)
- [host/image-tool.ts](../../src/host/image-tool.ts)：`renderDocumentImage`、`assertImageRoute` 与 `createImageDefinition`（`read_image` adapter）。
- [host/export-tool.ts](../../src/host/export-tool.ts)、[host/export-files.ts](../../src/host/export-files.ts)：`createExportDefinition` 与 bundle 文件提交。
- [host/mutation-guard.ts](../../src/host/mutation-guard.ts)：`guardMutation`、`assertTextMutationAllowed`。普通文本工具对 docio 资源、已读文档、文档扩展名的路径和带文档/压缩包签名的文件的写入、编辑与删除都以 `DOCUMENT_TEXT_WRITE_FORBIDDEN` 拒绝；`mountAdapters` 把它挂在宿主的 `fs/write-intent`、`fs/edit-intent` 和 `fs/delete-intent` 上。删除与写入使用同一判定：宿主的 `apply_patch` 按顺序执行操作且不回滚，对同一目标先删除后新增时，预检不会再为新增询问写入意图，若只拒绝写入，文档会在删除之后才被拒绝重建。删除的拒绝句为 `Binary documents cannot be deleted with ordinary text tools; remove the file by other means if that is intended`。
- [host/errors.ts](../../src/host/errors.ts)：`HostDocumentError`、`errorDiagnostic`、`errorCategory`、`safeRecovery`、`toHostError`。
- [host/schemas.ts](../../src/host/schemas.ts)、[host/values.ts](../../src/host/values.ts)：宿主 schema 类型视图、通用取值和诊断文本辅助函数；[host/index.ts](../../src/host/index.ts) 汇总转出上述公开名称。
- 窗口规划器计算字节预算、正文范围、当前提示与相关资源，文本渲染器负责输出编号行和页尾。[窗口规划](../../src/presentation/window.ts) · [文本渲染](../../src/presentation/text.ts)
- 搜索和大纲在固定叶上选取稀疏行，复用文本输出的字节预算、编号行语法和原生阅读卡片。[搜索](../../src/presentation/search.ts) · [大纲](../../src/presentation/outline.ts)
- [presentation/image.ts](../../src/presentation/image.ts)、[presentation/export.ts](../../src/presentation/export.ts)：图片结果与导出结果的模型文本。
- [presentation/error.ts](../../src/presentation/error.ts)：`composeErrorMessage`、`errorHint`、`joinSentences`，由结构化事实生成单行错误消息。
- [presentation/escape.ts](../../src/presentation/escape.ts)：`escapeLine`、`quote`、`truncate`、`truncateEscaped`、`codePointLength` 与省略号常量 `ELLIPSIS`，模型文本的单行转义、引用与截断。
- 宿主、读取和展示层共用 Word、工作簿、演示文稿和电子书的格式判定。[格式定义](../../src/document-formats.ts)
- [presentation/guidance.ts](../../src/presentation/guidance.ts)：工具描述、参数描述和系统提示段的静态文本。
- 元数据只携带路径、窗口及资源身份，供宿主卡片和会话重放使用。[展示元数据](../../src/presentation/meta.ts)
- [resource-uri.ts](../../src/resource-uri.ts)：纯函数 `parseResourceUri` 与 docio 路由白名单；合同断言、宿主层和 [resource-registry.ts](../../src/resource-registry.ts) 均引用它。
- [contracts.ts](../../src/contracts.ts)、[contracts/](../../src/contracts/)：当前 DSH 可注册的 schema 与额外语义断言。

## 注册与调用

`mountAdapters` 按 agent scope 增量协调工具覆盖，监听 agent 创建/销毁及 tools 变化。每项 binding 保存原工具的注册对象、read 捕获的原 image 注册对象和本插件的注册对象；依赖身份未变时保留原 definition 与注册，当前 step 的 `ResolvedToolSet` admission 继续引用同一身份。真正的提供者撤销、重绑或作用域限制变化只撤销相关 binding；原提供者的 `when` 作为注册选项交给宿主执行。

[tool-registry.ts](../../src/tool-registry.ts) 集中适配 [package.json](../../package.json) 中锁定的 DSH 只读 registry layers，按宿主的祖先覆盖、限制交集、own 层豁免顺序解析，并仅排除本 mount 拥有的确切注册。它保留底层注册对象身份，验证 layer/registration 形状；不兼容时明确失败。读取该视图不修改宿主 registry，也不通过临时注销来探测底层工具。[宿主注册兼容性](../known-limitations.md)

协调按父到子的 scope 顺序处理，子 agent 复用相同依赖的祖先 wrapper。export 是插件自有能力，由根 agent 注册并沿宿主 scope 规则继承；子 scope 限制继承 export 时不会新增本层豁免。agent 层已有其他提供者的同名工具时保留原工具，不注册同层增强。tools/change 的同步重入标记 dirty，由当前协调循环继续处理到稳定点；agent 销毁先标记 tombstone，再移除本插件的注册，即使 agents.list 尚保留它也不重新挂载。插件卸载先关闭协调，再恢复继承工具并关闭自己拥有的服务。

[fiber-lifecycle.ts](../../src/fiber-lifecycle.ts) 记录 Cordis fiber 当前的激活任务，供工具挂载与异步初始化端点使用。fiber 清除 `uid` 或发布新的 `inertia` 过渡任务后，旧挂载立即停止协调，正在同步通知中的注册在调用返回后撤销。

公开主要入口为 `read`、`export`，文档 `read_image` 与 `read(view="image")` 使用同一读取管线。普通文本沿用原 read；普通图片使用原 image 工具。read 的普通图片委托检查当前 step 的 read_image admission 和捕获的 image 提供者身份；没有 step 时仅无条件提供者可执行，不在执行期重跑 `when`。委托直接调用已绑定的定义，不再次 dispatch 同名 `read`。

| 参数 | 当前语义 |
|---|---|
| `file_path` | provider 路径、其支持的 file URI，或已注册的绝对 docio URI |
| `view` | `auto/text/image/outline`。文档 auto 返回文本，图像叶 auto 返回像素，outline 返回文档阅读大纲 |
| `pattern` | 修剪两端空白后为 1 至 200 个 Unicode 码点的字面搜索词。仅用于文档文本读取，与 image 和 outline 互斥 |
| `offset/limit` | 文本行窗口或搜索、大纲扫描的起始行，行号从 1 开始。搜索和大纲的 limit 限定返回条目数。图片调用不接受此参数 |
| `page` | 物理 PDF 页、源 slide，或 Office 打印/渲染页，不是 worksheet 序号 |
| `sheet/range` | 精确表名与闭合 A1 选择；range 要求 sheet，与 page 互斥 |

XLSX 工作表与范围资源提供对应的 `recalculated/` 路由。显式读取该路由时，Office 对原文件副本重算并返回独立资源；导出读取已发布的重算结果。

宿主按受支持的扩展名将原文件路径交给文档工具，运行时分派依据授权快照识别的实际格式。原生 XLSX 文本、搜索、大纲和文本格式导出由 Node 完成。XLSX 区域图、打印页转换和显式重算使用共享 `ctx.officeKit` 的不同能力。同一资源的 `docio://` 请求沿用注册表格式，并在读取或渲染前复核来源身份及内容摘要。

docio 叶已完成选择，不能叠加 page/sheet/range；view 不能暗中把图像叶变成文本。DOCX 原生页文本不可用；普通图片的 text 请求不启动 OCR。未知 `detail`/`detailed` 字段按参数合同拒绝。完整导出参数见 [导出模块](exports.md)。

## 错误消息

read、`read_image` 和 export 先确认参数是对象；read 与 export 再拒绝未声明的参数名。适配层的参数错误使用 `INVALID_ARGS`，消息为 `invalid arguments: <原因>`，原因沿用宿主原生措辞（如 `offset must be a positive integer`、`limit must be less than or equal to N`、`file_path must be a non-empty string`、`output_dir must name a new directory`），小写开头且不带句末标点。export 先解析来源再校验 `format` 及其选项：不存在的文件得到 provider 的 `cannot read "<path>": not found`，缺少 `format` 与不支持的 `format` 得到各自的消息并列出可用格式。

文档调用抛出的值都经 `toHostError` 归一：带 `DOCUMENT_*`/`INVALID_ARGS` code 的错误成为 `HostDocumentError`，宿主原生错误保持原样，其余值成为 `DOCUMENT_INTERNAL`。`HostDocumentError` 的消息是一个句子加至多一条提示（recovery 调用、重试或用户操作），为单个物理行且不超过 600 个 code point；category、stage、reason、retryClass、progress、recovery、residualPath 和诊断 slug 留在错误对象的 DTO 上。导出留下无法清空的输出目录时，消息后接一条不含路径的残留提示，目录只记录在 `residualPath`。归一规则、提示顺序和转义细节见 [输入校验与错误语义](validation-and-errors.md#错误与恢复)。

## 来源与显示

`resolveSource` 使用 `ctx.fs.resolve/stat/readByteRange` 提供有界 source 对象。`targetKey` 是文件系统提供者分配的来源标识，`resourceNamespace` 标识执行 world，会话 ID 提供 scope。对当前别名，`resolveReadSource` 在调用方的工作区查找登记，再由本次调用的文件系统解析和读取原路径。服务校验来源标识、world 和字节快照，PDF 另校验 scope。嵌入文档经最外层演示稿授权。[资源模块](resources-and-reading.md)

原文件路径的普通文本读取从第 1 行开始时，发布前遇到 `DOCUMENT_SOURCE_CHANGED` 会在同一总时限内重新解析并授权来源，再完整读取一次。绑定资源 URI、续读、搜索和大纲各自只尝试读取一次。

工具返回 `schemaVersion=5` 的 `docio-text`、`docio-search`、`docio-outline`、`docio-image` 或 `docio-export`。普通文本和图片继续由其宿主 provider 处理。

文本输出依次包含路径、类型、内容区域。内容区域包含一行资源根与文档事实、当前窗口适用的提示和相关资源、带编号的正文及一行页尾。标题显示来源的 `root`。固定版号读取的 `root` 等于 `source.versionRoot`；普通别名在首次观察到来源字节变化前使用稳定别名根，此后使用当前版本根。正文的相对标记以标题给出的 `root` 为基准。源文本的换行与控制字符在单个编号行内转义。Word 附属 story 可从根下的 `index.txt` 找到，PDF 物理页索引在 `page-index.json`。

此前已登记的来源字节发生变化后，当前版本的下一次成功文档读取在 `<content>` 第一行输出 `(Note: The document content has changed.)`。首次变化时，随后另有一行 `(List versions with file_path="docio://.../versions". Append /N to that URI to read version N.)`；长别名以输出中显示的地址为准。canonical/metadata 的 `versionHistoryHelp` 在该行出现时为 `true`。该别名后续变化只显示通知行。文本、搜索、大纲和图像读取共用提示状态；图像读取包括 `read(view="image")` 与 `read_image`。每个公开别名对每次观察到的字节变化显示一次，状态持久化并可跨服务重启。历史版本读取、`/versions` 列表和导出不消费提示；初次登记和仅阅读配方变化不会显示提示。失败的读取不消费提示。结果公开 `source.version`；固定版号读取始终提供 `source.versionRoot`，普通别名读取在观察到来源字节变化后提供。`resourceUri` 与 `window.next.file_path` 在首次变化前使用稳定别名，在此之后固定所选版本。续读使用偏移量。

读取 `docio://<mount>/versions` 使用有界的纯文本响应分页列出该公开别名的已提交版本，包括当前版本。列表项含版本号、可调用的版号根 URI 与当前标记，不含来源摘要，并返回普通 read 的完整 metadata。宿主先做一字节读取权限探测和实时来源 stat；列表读取别名索引，不解析文档内容、不建立或切换版本，也不消费内容变化提示。分页参数为 `offset` 和 `limit`。

省略叶路径的文档 URI 默认读取 `reading.txt`。演示稿正文标记和嵌入文档索引对当前且未观察到来源字节变化的子版本给出稳定子文档地址；归档和原始来源 JSON 使用固定版号地址。相应资源指向同一个子文档阅读叶。

未指定 `limit` 时，`documentReadBytes` 默认取 16384 字节，规划器可在接近预算时停在单元边界。显式 `limit` 以行计且受 `readLimit` 约束。完整输出遵守 `readMaxBytes`。非末窗口在页尾给出下一行号和 `window.next.file_path`，其中保留所选版本；调用方沿用该路径并传入下一 `offset`。

卡片元数据中的 `path/offset/lines/totalLines` 对应本次正文，`docio` 记录类型、URI 和续读位置。表头等补充上下文不占用正文行号。图片以持久附件传递，模型文本与卡片元数据均来自本次结果。

搜索和大纲使用相同的路径、内容区域和页尾结构，结果行号保持固定叶中的原值。卡片的 offset 对应扫描起始行，lines 只含命中行或大纲条目。结果的 `scanned` 给出本次扫描范围，`more.offset` 与版本化的 `window.next.file_path` 对应后续扫描。页尾给出续读或从条目读正文的 `offset` 和路径，并列出须保留的选择器；续读时沿用原路径，搜索保留 pattern，大纲保留 `view="outline"`。

搜索投影按行索引来源文字，跳过生成的分区标记和样式属性，在来源允许的行段内合并软换行。匹配使用 NFKC 和 Unicode 大小写折叠。别名包括忽略布局用的不可见字符、PDF 有源证据的软连字符、电子书注音的基文与读音，以及同一工作表单元格内的换行。跨行命中注明正文起止行，别名命中标记匹配方式。工作簿搜索附当前扫描的工作表覆盖，未读表按其表名另行读取。没有命中时页尾说明所扫描的表示与行范围。

普通 edit/write/str_replace_editor 对 docio URI、文档扩展名及已识别的二进制别名拒绝写入；成功读了文档不代表读到了可覆盖源文件的文本版本。

## 改动检查

文档读取的返回值在三处核对：执行返回前按 `kind` 取 v5 schema 的对应分支校验形状并检查字段间关系（`assertDocioRead`），此时尚未登记读取副作用；宿主对冻结快照校验输出 schema 后，`render` 再做一次完整核对，覆盖被 `tools/post-execute` 替换过的值；`presentationMeta` 投影的是 `render` 刚核对过的同一个冻结对象，只检查字段间关系（`assertDocioInvariants`）。参数说明文字只在 `presentation/guidance.ts` 中维护，参数 schema 文件不带说明。

参数、执行校验、canonical schema、纯 renderer、提示、展示元数据应一起核对。宿主 raw schema 使用其实际支持的类型形式；数值范围和跨字段约束不能只靠 schema。

宿主合同测试覆盖原生委托、来源重新授权、URI 续读、渲染边界与卡片重放。[集成用例](../../test/adapter.test.js) · [合同用例](../../test/host-contract.test.js) · [错误用例](../../test/host-errors.test.js)

PDF 文本入口先完成整篇原生抽取再返回固定行窗口；`[page n]` 是生成的物理页号，包含封面与空提取页，不是纸面印刷页码。模型可用 `read(file_path=原文件,view="image",page=n)` 取得该物理页图，利用自身多模态能力核实可疑文字、表格、公式、图示和版面；默认文字与显式页图均不调用额外 OCR/VLM 服务。

图片头部给出实际来源格式、已知的页或工作表选择、证据类型和资源 URI。图片像素随其后的持久附件返回。图片卡片元数据保存路径和资源 URI，附件尺寸保存在返回值。对文档，`read_image` 与 `read` 的图片模式接受相同的有效选择。
