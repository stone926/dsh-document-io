# 架构导航

DSH 的包管理器为目标环境安装插件及平台依赖。模型读取内嵌图时，[宿主工具](../src/host/image-tool.ts)按附件服务接受的 MIME 提交图像。无需裁剪的受支持源图保留原始字节。裁剪、格式转换、PDFium 页像素编码和显式 PNG 导出按需使用[图像后端](../src/sharp-runtime.ts)。工作表选区图由当前 OfficeKit 渲染。

先读 [设计原则](design.md)，具体行为按下列模块查阅。Node 源码为严格 TypeScript；开发构建输出模块化 ESM，生产构建分别打包 Host、CLI 及各格式的 Node worker，第三方依赖保持 external。JSON 合同、声明闭包和符号表 随包分开分发；source map 与构建审计清单保存于发布档案。

- [宿主接入与工具合同](modules/host-contracts.md)：按底层注册身份增量协调 agent scope 下的工具扩展，处理参数、FS 来源访问、canonical value、模型内容和持久附件；[只读注册视图](../src/tool-registry.ts) 集中适配固定宿主的 scoped layers。主要入口为 `src/index.ts`、`src/config.ts`、`src/host/`、`src/presentation/`、`src/resource-uri.ts`、`src/contracts*`。
- [资源与固定窗口阅读](modules/resources-and-reading.md)：把原生来源绑定为固定表示，协调 PDF 整篇原生抽取、一次发布、投影、资源 URI 和精确续读。PDF、PPT/PPTX 与 XLS/XLSX 按来源和配方共用冻结状态及稳定文件名挂载；来源内容版本以递增整数登记。首次观察来源字节变化前，默认地址保持未版本化；之后默认地址固定到当前版本，`/versions` 列出已提交版本。资源路由定位页、幻灯片、工作表或范围，再选择正文、图像或证据叶。文本叶保存告警、引用行范围和阅读单元等事实。续读使用返回路径和偏移量。主要入口为 `src/document-resources.ts`、`src/reading-facts.ts`、`src/workbook-routes.ts`。
- [搜索与大纲](modules/host-contracts.md#来源与显示) 使用冻结阅读的行号、来源块及页或工作表范围。`src/presentation/search-projection.ts` 提供来源文字、单元格和注音的匹配形式，`src/presentation/search.ts` 把匹配映射回窗口的行号与续读参数。
- [存储、服务与生命周期](modules/storage-and-lifecycle.md)：按 workspace 创建服务，维护快照、临时缓存、持久注册表、共享计算和清理所有权。主要入口为 `workspace-services.ts`、`document-service.ts`、`resource-registry.ts`、`resource-payloads.ts`、`cache.ts`、`paths.ts`；`addressed-files.ts` 按内容摘要命名并保存文件，`bounded-tasks.ts` 限定同一存储步骤内并行的文件操作数。
- [PDF 原生文字](modules/resources-and-reading.md#pdf-原生文字)使用 `pdf-worker-client.ts` 调度 `pdf-worker.ts` Node 子进程。PDFium 取得完整文档或指定物理页的文字、字符位置、分区边框和表格线证据。文字 worker 将可定位的 `/ActualText`、`/ToUnicode` 与已核实的 Type 1 字形绑定到源对象及页内文字范围，按原始操作数和嵌入字体恢复可确定的私用字符，并在页面证据中记录符合条件的带软遮罩图形。原 PDF 与 Word 布局 PDF 共用同一提取器。
- [Office 结构提取与子进程](modules/worker-and-parsing.md)通过 Node Office 子进程检查旧式容器、准备转换副本和解析 PPTX。`pptx-parser.ts` 按源顺序读取选定幻灯片，使用原始 PPT 的活动文本与字体证据校验符号，并关联可读取的嵌入文档、表格、图表、公式及预览。`word-reader.ts` 使用线程处理 DOCX，同一 Office 子进程从原始 DOC 提取 ObjectPool、字段及正文。
- [Word 源图、投影和恢复](modules/word-source-graph.md)：DOCX OPC 盘点、DOC 原始字段绑定与归一化对应、同源符号/公式文字兜底、drawing 残留责任、标题中的装饰图形、正文叶路径标记与故事内联、问题账本与按需渲染及布局 PDF 页文本。`word-scan.ts` 协调 DOC 归一化与源快照，`word-reader.ts` 管理运行 `word-worker.ts` 的线程。`word-body.ts` 分批建立大型 DOCX 的正文行索引，`word-evidence-windows.ts` 提供两份 JSON 证据的行窗口，`word-graph-store.ts` 保存完整行式源图，`word-source-evidence.ts` 按需读取 XML、包部件及图片像素。正文读取和导出通过 `word-projector.ts` 共用同一语义投影管线（`word-projection-core.ts`、`word-projection-model.ts`）和文本/便携渲染器（`word-render-text.ts`、`word-render-portable.ts`）。
- [数学公式阅读表示](modules/math-readability.md)涵盖数学字母变体、字符字体与 OMML 运行样式合并、源结构和 LaTeX 投影。PPTX 和 DOCX 共用 `office-math-latex.ts` 与 `office-math-omml.ts`，并通过 `word-embedded-object.ts` 解码 Equation Native 和 AxMath Contents。Word 的 EQ 字段使用 `word-eq.ts`。

- [工作簿与表格投影](modules/workbooks-and-grids.md)：读取稀疏 OOXML 记录，保留精确值、公式缓存和单元格批注，生成稀疏地址记录和表内坐标，提供规范工作表/范围路由、CSV/TSV 与按需详情。工作簿挂载保存目录，工作表及范围叶从冻结工作表记录惰性生成。入口为 `xlsx-reader.ts`、`xlsx-package.ts`、`xlsx-sheet.ts`、`xlsx-comments.ts`、`selection.ts`、`workbook-routes.ts`、`grid.ts`、`cell-records.ts`、`table-records.ts`。
- [电子书阅读](modules/ebooks.md)：EPUB spine 及有来源链接的补充 HTML、MOBI6 文本记录与 AZW3/KF8 章节的结构读取，使用独立 Node worker、展开预算、来源映射和共享表格投影。`ebook-styles.ts` 计算静态样式，`ebook-reading.ts` 区分生成标记与源文字并保留标记的完整性。`ebook-images.ts` / `ebook-package.ts` 提取本包图像、CSS、字体和声明媒体，`ebook-assets.ts` 校验产物，`ebook-projection.ts` 发布章节与图像资源，`ebook-image-cache.ts` 保存图片绑定索引及按需规范化结果，`ebook-export.ts` 输出保留源 DOM/CSS 的离线 HTML。`ebook-evidence.ts` 以压缩证据块和稀疏行索引提供 JSON 窗口，章节证据复用根数据的字节范围。
- 跨格式字体与阅读语义由 `font-sfnt.ts`（SFNT/TTC/WOFF/WOFF2 容器校验、元数据解析与单面提取）、`font-charset.ts`（GDI/PDF 字符集与跨区域字体别名）、`font-catalog.ts`（跨平台系统/办公/用户字体索引与 cmap 覆盖检索）、`font-theme.ts`（Office DrawingML 主题字体声明）、`table-semantics.ts`、`reading-semantics.ts`、`symbol-maps.ts`（按字体查历史编码表）、`font-pua.ts`（嵌入字面的 cmap 与字形名）及 [font-pua-policy.ts](../src/font-pua-policy.ts)（Word 和 PDF 共用的候选排序与冲突记录）复用，各载体适配器提供字体、图片、坐标和来源证据。
- [图片与 Office 路径](modules/images-and-office.md)使用 Node PDFium 渲染原 PDF 和 Office 布局 PDF。DSH 共享服务 `ctx.officeKit` 直接绘制源幻灯片和工作表区域，转换 Office 布局 PDF、归一化旧格式以及执行显式重算。演示稿内嵌图由 `picture-resources.ts` 和 `pptx-pictures.ts` 处理。
- [导出与文件提交](modules/exports.md)：完成选定表示，生成主文件/资产/sidecar，并通过宿主写权限提交新目录 bundle。资源侧由 `DocumentResources.export` 调用 `portable-export.ts` 与 `portable-text.ts`，宿主入口为 `src/host/export-tool.ts` 和 `src/host/export-files.ts`。
- [输入校验与错误语义](modules/validation-and-errors.md)：检查容器识别、解析资源与产物边界，区分策略、能力、输入、转换、取消及重试建议，并把工具调用抛出的值统一为单行错误消息。进程内存分配失败与文档的容量预算分开处理；即使在可选的图片、公式或字段提取步骤中，分配失败也会结束本次 worker 请求。主要入口为 `cfb-directory.ts`（宿主侧复合文件格式探测）、`legacy-office.ts`、`cfb-file.ts`、`pptx-package.ts`、`validate-result.ts`、`errors.ts`、`office-errors.ts`、`host/errors.ts`、`presentation/error.ts`。
- [开发验证与发布边界](modules/development-and-packaging.md)：记录配置层次、依赖准备、测试入口、语料审计和开发文档排除规则。主要入口为 `scripts/`、`test/`、`package.json`。
- [诊断 CLI](modules/initialization.md) 在本机运行合成文档，检查 Node 读取器和页图。

## 类型边界

Word 线程在遍历 DOCX 的 OMML 节点时计算 LaTeX、递归源文本和诊断。`word-eq.ts` 解释 EQ 域指令及其字符样式范围。表示和诊断绑定同一来源对象。同一线程从 CFB 读取嵌入对象、解码 Equation Native 和 AxMath Contents，并将来源摘要绑定到公式。BMP 预览通过 `office-bitmap.ts` 解码；WMF/EMF 在 Windows x64/ARM64 上由 `office-gdi-fonts.ts` 与 `office-gdiplus.ts` 结合进程私有字体注册和缺失符号回退经 GDI+ 绘制，在其他平台或显式选择 `metafile-svg` 时由 `office-metafile-svg.ts` 转为 SVG 后经 Sharp 栅格化。`doc-binary-graph.ts` 静态读取原始 DOC 主 story 文本，`doc-fields.ts` 和 `doc-styles.ts` 绑定并评估原始字段；`doc-eq.ts` 依据原字段 CP、字体表及有效字符格式生成 EQ 指令、样式范围和摘要。`doc-bookmarks.ts` 在转换副本中写入字段身份书签，`word-original-fields.ts` 验证转换后的对应公式，发布已解码的原字段公式主体及尾部诊断，并可在明确空书签范围内恢复原 EQ 对象；`doc-picf.ts` 验证原始 PICF/OfficeArt PNG，`doc-field-picture.ts` 发布通过来源和可见性检查的缓存图片；原始二进制图与归一化图分别保存。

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
