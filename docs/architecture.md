# 架构导航

先读 [设计原则](design.md)，具体行为按下列模块查阅。Node 源码为严格 TypeScript；开发构建输出模块化 ESM，生产构建分别打包 Host、CLI、client 及各格式的 Node worker，第三方依赖保持 external。JSON 合同、声明闭包和 Python worker 随包分开分发；source map 与构建审计清单保存于发布档案。

- [宿主接入与工具合同](modules/host-contracts.md)：按底层注册身份增量协调 agent scope 下的工具扩展，处理参数、FS 来源访问、canonical value、模型内容和持久附件；[只读注册视图](../src/tool-registry.ts) 集中适配固定宿主的 scoped layers。主要入口为 `src/index.ts`、`src/config.ts`、`src/host/`、`src/presentation/`、`src/resource-uri.ts`、`src/contracts*`。
- [资源与固定窗口阅读](modules/resources-and-reading.md)：把原生来源绑定为固定表示，协调 PDF 整篇原生抽取、一次发布、投影、资源 URI 和精确续读。文本叶保存告警、引用行范围和阅读单元等事实。读取时服务根据绑定身份、资源路由和叶的内容身份计算修订令牌，并把它放入返回窗口。主要入口为 `src/document-resources.ts`、`src/reading-facts.ts`。
- [存储、服务与生命周期](modules/storage-and-lifecycle.md)：按 workspace 创建服务，维护快照、临时缓存、持久注册表、共享计算和清理所有权。主要入口为 `workspace-services.ts`、`document-service.ts`、`resource-registry.ts`、`resource-payloads.ts`、`cache.ts`、`paths.ts`；`addressed-files.ts` 按内容摘要命名并保存文件，`bounded-tasks.ts` 限定同一存储步骤内并行的文件操作数。
- [PDF 原生文字](modules/resources-and-reading.md#pdf-原生文字)使用 `pdf-worker-client.ts` 调度 `pdf-worker.ts` Node 子进程。PDFium 取得完整文档或指定物理页的文字与字符证据，生成固定阅读和诊断产物。原 PDF 与 Word 布局 PDF 共用同一提取器。
- [Python worker 与结构提取](modules/worker-and-parsing.md)通过私有 JSONL 协议处理 PPTX 幻灯片结构、Word 嵌入 OLE 对象、Pillow 图片预览和原始二进制 DOC 提取。主要入口为 `worker-supervisor.ts` 和 Python worker 的 `__main__.py`、`backend.py`、`serializer.py`、`word_binary*.py`、`word_protocol.py`、`pptx_document.py`、`pptx_reader.py`。
- [Word 源图、投影和恢复](modules/word-source-graph.md)：DOCX OPC 盘点、DOC 原始字段绑定与归一化对应、同源符号/公式文字兜底、drawing 残留责任、正文叶路径标记与故事内联、问题账本与按需渲染及布局 PDF 页文本。`word-scan.ts` 协调 DOC 归一化与源快照，`word-reader.ts` 管理运行 `word-worker.ts` 的线程。`word-body.ts` 分批建立大型 DOCX 的正文行索引，`word-evidence-windows.ts` 提供两份 JSON 证据的行窗口，`word-graph-store.ts` 保存完整行式源图，`word-source-evidence.ts` 按需读取 XML、包部件及图片像素，正文和导出共用 `word-projector.ts`。
- [数学公式阅读表示](modules/math-readability.md)：LaTeX 同类样式片段整理、单原子脚标/根号分组精简、命令边界及源结构明确的函数名称；DOCX 的入口为 `office-math-latex.ts`、`office-math-omml.ts` 和 `word-eq.ts`。PPTX 和二进制公式由 Python 转换器处理。

- [工作簿与表格投影](modules/workbooks-and-grids.md)：读取稀疏 OOXML 记录，保留精确值与缓存语义，生成稀疏地址记录和表内坐标，提供 CSV/TSV 与按需详情。入口为 `xlsx-reader.ts`、`xlsx-package.ts`、`xlsx-sheet.ts`、`selection.ts`、`grid.ts`、`cell-records.ts`、`table-records.ts`。
- [电子书阅读](modules/ebooks.md)：EPUB spine 及有来源链接的补充 HTML、MOBI6 文本记录与 AZW3/KF8 章节的结构读取，使用独立 Node worker、展开预算、来源映射和共享表格投影。`ebook-styles.ts` 计算静态样式，`ebook-reading.ts` 区分生成标记与源文字并保留标记的完整性。`ebook-images.ts` / `ebook-package.ts` 提取本包图像、CSS、字体和声明媒体，`ebook-assets.ts` 校验产物，`ebook-projection.ts` 发布章节与图像资源，`ebook-image-cache.ts` 保存图片绑定索引及按需规范化结果，`ebook-export.ts` 输出保留源 DOM/CSS 的离线 HTML。`ebook-evidence.ts` 以压缩证据块和稀疏行索引提供 JSON 窗口，章节证据复用根数据的字节范围。
- 跨格式阅读语义由 `table-semantics.ts`、`reading-semantics.ts`、`symbol-maps.ts`、`symbol_maps.py` 和 `table_semantics.py` 复用，各载体适配器提供字体、图片、坐标和来源证据。
- [图片与 Office 路径](modules/images-and-office.md)使用同一个 Node PDFium 渲染器生成原 PDF、Word 布局 PDF、包含源幻灯片的演示稿布局 PDF 和工作簿打印 PDF 的物理页图。DSH 共享服务 `ctx.officeKit` 转换 Office 布局 PDF、生成工作表区域图、归一化旧格式以及执行显式重算。演示稿内嵌图由 `picture-resources.ts` 和 `pptx_pictures.py` 处理。
- [导出与文件提交](modules/exports.md)：完成选定表示，生成主文件/资产/sidecar，并通过宿主写权限提交新目录 bundle。资源侧由 `DocumentResources.export` 调用 `portable-export.ts`，宿主入口为 `src/host/export-tool.ts` 和 `src/host/export-files.ts`。
- [输入校验与错误语义](modules/validation-and-errors.md)：检查容器识别、解析资源与产物边界，区分策略、能力、输入、转换、取消及重试建议，并把工具调用抛出的值统一为单行错误消息。进程内存分配失败与文档的容量预算分开处理；即使在可选的图片、公式或字段提取步骤中，分配失败也会结束本次 Python worker 请求。主要入口为 `cfb-directory.ts`（宿主侧复合文件格式探测）、`validation.py`、`legacy_*.py`、`validate-result.ts`、`errors.ts/.py`、`office-errors.ts`、`host/errors.ts`、`presentation/error.ts`。
- [开发验证与发布边界](modules/development-and-packaging.md)：记录配置层次、依赖准备、测试入口、语料审计和开发文档排除规则。主要入口为 `scripts/`、`test/`、`worker/tests/`、`package.json`。
- [隔离初始化与 CLI](modules/initialization.md)：描述宿主初始化服务、profile 绑定、版本化私有环境、能力验证以及 CLI/doctor 入口。主要入口为 `setup-manager.ts`、`setup-storage.ts`、`setup-runtime.ts`、`cli.ts` 和 `doctor.ts`。
- [初始化 GUI 接入](modules/environment-setup.md)：描述 DSH Host 上下文解析、owner-only Typert RPC 与 activation/config 页面。主要入口为 `setup-host.ts`、`setup-remote.ts` 和 `client.js`。

## 隔离初始化入口

Host 插件 `apply()` 创建 `SetupManager` 并注册生命周期。Typert 的 `docioSetup` RPC 提供 `inspect`、`plan`、`start`、`status`、`cancel`、`verify`，浏览器 client 通过 activation 引导和 config 页面调用这些 RPC，`docio` CLI 调用同一个 manager。GUI 和 CLI 使用 Host profile 名作为绑定作用域，运行期读取同一份 DSH home 下的初始化状态。doctor 独立检查 Node 能力，并使用已验证的 profile binding 检查 Python 能力。

`SetupManager` 只将安装来源解释器作为只读 base，在 `document-io` 私有根内创建带所有权记录的环境代次。只有通过 worker 协议、锁与项目摘要、解释器身份和能力检查的代次才会形成 profile binding。私有环境检查包含合成 PPTX。PDF 原生文字和物理页图由 Node 后端检查。

## 类型边界

Word 线程在遍历 DOCX 的 OMML 节点时计算 LaTeX、递归源文本和诊断。`word-eq.ts` 解释 EQ 域指令及其字符样式范围。表示和诊断绑定同一来源对象。Python 的 `word_jobs.py` 接收嵌入 OLE 对象及待渲染的保存图片。`word_mtef.py`、`word_mtef_v3.py` 和 `word_axmath.py` 分别解码 Equation Native 和 AxMath Contents 二进制流，`word_eq.py` 处理原始 DOC 字段。`word_materializers.py` 还按像素预算生成位图及 WMF/EMF 静态预览，记录实际栅格尺寸和来源格式。`word_binary.py` 静态读取原始 DOC 主 story 文本，`word_binary_fields.py` 和 `word_binary_styles.py` 绑定并评估原始字段；`word_binary_eq.py` 依据原字段 CP、字体表及有效字符格式生成 EQ 指令、样式范围和摘要。`word_binary_bookmarks.py` 在转换副本中写入字段身份书签，`word-original-fields.ts` 验证转换后的对应公式，并可在明确空书签范围内恢复原 EQ 对象；`word_binary_pictures.py` 验证原始 PICF/OfficeArt PNG，`word_field_pictures.py` 发布通过来源和可见性检查的缓存图片；原始二进制图与归一化图分别保存。

`service-types.ts` 定义来源、配置、快照与服务参数；`worker-types.ts` 描述 JSONL 请求/结果；`office-types.ts` 描述 Office/native 边界。`grid-types.ts` 保存稀疏工作簿记录、合并区域、源行范围与表格位置类型；`resource-types.ts` 区分文本资源、PDF 原生页索引和图片配方，定义存储形式的告警、引用和阅读单元及其 canonical 形式（`AlertDto`、`ReferenceDto`），并定义阅读窗口、服务交给宿主的 `WindowCandidate`、图片附件及导出 bundle。动态 provider 与 JSON 输入在运行时校验；领域模块使用明确类型，类型检查不替代产物验证。

## 主调用关系

```text
DSH tool → host adapter → WorkspaceServices → DocumentService → DocumentResources
                                                   ↕                ↕
                                          worker / Office     ResourceRegistry
                                                   ↓
                                                IR / PNG
                                                   ↓
                                  文本投影 / attachment / export bundle
```

`DocumentResources` 会回调 `DocumentService.derive/render`，不是单向流水线。普通文本/普通图片委托宿主原工具；`export` 文件提交与图片附件保存分别发生在各自 adapter 中。

资源协调器持有注册表和共享任务，组织叶发布与格式分派。绑定、窗口候选、结构投影、工作簿资源和可移植导出各有独立实现，按需使用协调器持有的服务和注册表。[资源与固定窗口阅读](modules/resources-and-reading.md)

文本窗口、搜索和大纲共用服务的固定叶选择。窗口交给规划器的候选包含有界正文，搜索和大纲规划器取完整叶及阅读单元，按原行号生成稀疏结果。[资源与固定窗口阅读](modules/resources-and-reading.md#搜索和大纲)
