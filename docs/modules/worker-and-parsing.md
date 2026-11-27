# Python worker 与结构提取

源码入口为 [worker-supervisor.ts](../../src/worker-supervisor.ts)、[协议分派](../../worker/dsh_document_worker/__main__.py)、[后端](../../worker/dsh_document_worker/backend.py)、[演示稿解析](../../worker/dsh_document_worker/pptx_document.py)和[序列化](../../worker/dsh_document_worker/serializer.py)。

## 私有协议

`WorkerSupervisor` 管理串行子进程及其有界队列。请求时限从入队开始，包括排队、进程启动和执行。排队超时只移除本次请求，执行超时则终止该请求所在的进程。队列深度来自 `maxQueuedJobs`（默认 32）。生产服务按需启动 Python 结构解析进程和 Node PDFium 进程，各自维护队列。共享 Office 服务管理自身的队列。只有 supervisor 当前持有的子进程可以完成或终止当前请求。队列排空后进程保留 120 秒（`IDLE_MS`，构造选项 `idleMs`），期间到达的请求由同一进程处理。进程在空闲达到时限后停止，下一个请求启动新进程。停止期间到达的请求等进程停止后开始。

[PDF worker](../../src/pdf-worker-client.ts)在普通 Node 宿主使用 `process.execPath`。Electron 桌面宿主提供绝对路径 `DSH_PRIMARY_RUNTIME`，PDF worker 从中启动桌面自带的独立 Node。Electron 的 Node 模式无法稳定加载 Windows PDFium 原生绑定。独立 Node 缺失时，PDF worker 返回启动错误。Python worker 继续使用其已配置的解释器。

协议当前为 `protocolVersion=3` 的 JSONL，请求/响应 frame 上限 64 KiB。响应只携 metadata/私有相对 artifact 名，大型 IR、图片和输入通过私有目录传递。ID、协议版本、返回形状及 artifact 内容还要经 Node 校验。`word_prepare_doc` 仅在生成副本时返回可选字符串摘要 `preparedSha256`；`unavailable`、`not-needed` 的响应省略该字段，完整 preparation artifact 仍记录状态及诊断。

[请求循环](../../worker/dsh_document_worker/__main__.py)把一次操作的失败归为三类：[exhaustion.py](../../worker/dsh_document_worker/exhaustion.py) 的 `memory_exhausted` 判定为内存耗尽时回传 `DOCUMENT_TOO_LARGE`（reason `memory-exhausted`，retryable，句子 `The document worker ran out of memory.`），响应带 `retireWorker` 并在写出后以退出码 3 结束进程，supervisor 停掉该进程，下一个请求启动新进程；其余 `DocumentError` 回传自身的 code、stage 与 reason；其他异常回传 `DOCUMENT_OPERATION_FAILED` 与异常类型名。

`memory_exhausted` 沿异常的 `__cause__`/`__context__` 链查找一次失败的分配，解析器把库的失败包装成损坏、类型不符或后端不可用时，原始失败仍在链上。链上的一环按以下形式之一计入：`MemoryError`；Pillow 编解码器报告的 `out of memory[ error] when reading/writing image file`（无 errno）；errno 为 `ENOMEM` 或 Windows 错误码为 1455（提交上限）的 `OSError`；消息含操作系统内存不足文本的 `ImportError`（原生模块无法映射）；libxml2 错误类型为 `XML_ERR_NO_MEMORY` 的 lxml 错误（消息为 libxml2 自身尺寸上限的除外，例如 `huge text node`），以及内部错误类型且没有消息的 lxml 解析失败；expat 的 `XML_ERROR_NO_MEMORY`。捕获宽泛异常或 XML 解析错误后带着部分结果继续执行的处理器（ZIP 目录预检、演示稿的兼容标记展开与图表/图示/备注/批注读取、原始 DOC 字段与嵌入对象的可选解析环节）先调用 `handling_memory_exhaustion()`，是内存耗尽就原样重新抛出。

请求同时携带宿主容量配置。Python worker 在每次调用前校验正整数容量字段，包括 `maxDocumentPages`（上限 5000）、`maxImagePixels`（上限 67108864）、`maxImageBytes`（上限 33554432）、`maxLineChars`（上限 2000）、`maxImageDimension`（上限 16384）、`parseTimeoutMs` 与 `officeRenderTimeoutMs`（上限 600000）。超出上限返回 `DOCUMENT_INVALID_ARGUMENT`。`pageLimit` 控制演示文稿 `inspect` 是否应用阅读页数预算。Word XML 预算 `maxXmlBytes`（默认 512 MiB）、`maxXmlDepth`、`maxXmlNodes`（默认 10000000）和 `maxXmlTextChars`（默认 16777216）都是宿主 `Config` 字段，从同一配置到达源图读取。容器预算 `maxArchiveEntries`（默认 50000）与 `maxUncompressedBytes`（默认 1 GiB）同样由宿主下发，约束 ZIP/CFB 条目数与解压总量。

| 操作 | 工作范围 |
|---|---|
| `health` | Python 依赖版本及演示文稿或 Word 解析指纹 |
| `inspect` / `prepare_legacy` | 容器检查 / 经证明的旧 CFB 尾部 padding 副本 |
| `parse` | 解析已验证的 PPTX。幻灯片选择使用宿主的块索引 |
| `word_math` / `word_image` | Node 读取线程提交嵌入 OLE 对象作业，按需请求 Pillow 生成保存图像的预览。OLE 元数据、载荷和结果通过私有任务目录传递。图像返回 PNG 及其尺寸。 |
| `word_legacy` / `word_binary` / `word_prepare_doc` | 原 DOC ObjectPool/字段盘点、原始二进制主 story 图及归一化前字段书签副本。二进制图通过带摘要 manifest 返回，legacy/preparation metadata 通过独立 artifact 返回。 |

## 解析事实

Node PDF 进程使用同一 PDFium 后端检查物理页、提取文字并生成页图。`render_page` 返回 PNG 尺寸和实际裁剪坐标。公共 PDF 文字、文字导出及 Word 布局页的文本处理见 [PDF 原生文字](resources-and-reading.md#pdf-原生文字)。

Node 文字进程把字形边界换算到旋转后的物理页。字形边界与有效页框部分相交时也会保留。对于内容流中的路径裁剪，读取器把各段的端点和曲线控制点换算到页坐标，取各路径外接矩形的交集。嵌套 Form XObject 继承外层裁剪并应用自身变换。与页面坐标轴平行的矩形裁剪范围可直接确定，斜向或曲线路径、内孔以及彼此分离的子路径只确定外接范围。缺少可靠边界的字形保留在原生文本中，页内不可见的 OCR 文字也可读取。完全落在边界外的文字从页字符串及阅读投影中剔除，跨越被剔除文字的已生成分隔符合并为一个边界。无原生字符的页直接进入空页处理。有文字的单页最多遍历一百万个图形对象、裁剪路径和路径段，超出时返回 `DOCUMENT_TOO_LARGE`。实现见 [pdfium-engine-clip.ts](../../src/pdfium-engine-clip.ts)。

当 `FPDFText_GetText` 跳过有原生字符索引的字形时，读取器取该索引上的 Unicode 值，缺少可用值时使用 U+FFFD，并计入 `PDF_UNICODE_MAPPING_ERRORS`。源文本保留控制码，阅读投影把除制表和行尾之外的 C0 控制码、DEL 及 C1 控制码显示为 `\uXXXX`。来源映射采用裁剪和字符恢复后的原生页字符串的 UTF-16 偏移。

PPTX 元数据根据包根关系定位主部件，以 `sldIdLst` 及主部件关系确定顺序。达到 `maxDocumentPages` 时，元数据保存前缀、实际源页数和省略数。`pptx_package.py` 按关系选取前缀及其依赖，保留原 OPC 部件名、讲者备注、版式和媒体。元数据、关系部件及入选的 XML 部件在解压前检查 `maxXmlBytes`。包条目数和解压总量按源包计算，各项准入预算参与解析指纹。正文与块索引按选定页生成，来源定位保留原 XML 文件名。

宿主向结构解析请求传入已绑定的 `parserFingerprint`。解析器用当前依赖、版本和配置重新计算身份，身份不同会终止该次读取。

DOCX 与归一化包的 `word-graph.jsonl` 及正文投影由 Node 线程生成，宿主验证并登记摘要。原始 DOC 二进制读取仍由 `word_protocol.publish()` 写出普通 `word-graph.json` 和资产清单；宿主校验其合计字节数、各文件摘要与图引用后转存为同一行式格式。

DOCX 的默认读取指纹由 `WordReader.fingerprint()` 根据 Node 读取和公式转换实现、Node 的 Unicode 数据版本、Python 嵌入对象与原始 DOC 模块、锁文件和有效预算生成。字段、准入和恢复见 [Word 模块](word-source-graph.md)。

## 演示稿结构与阅读顺序

`pptx_compat.py` 在私有副本中展开 AlternateContent，处理数学对象、字体证据及 OLE 预览，并将归一化过程写入兼容性审计。每个 `Choice` 的 `Requires` 依该元素作用域解析为命名空间 URI，保留第一个要求均受支持的 Choice。已支持的 URI 包含 Transitional DrawingML 图表和 SmartArt 数据；Strict URI 不在这组准入范围内。没有符合条件的 Choice 时采用 Fallback，没有 Fallback 时移除该替代内容。已选分支含原生图片或非 OLE 图形框时保留，包括文字位于关联部件的图表和 SmartArt；空文本和空数学结构仍可使用对应的文字或图片回退。入选部件组成的包与展开后的包各写入一个 `SpooledTemporaryFile`：16 MiB 以内保存在内存，超过后转入输出目录中的无名临时文件；后续步骤经写入时的同一句柄读回，解析返回时句柄关闭。两步都无改动的包直接从来源快照读取。`pptx_reader.py` 加载一次 python-pptx Presentation，遍历幻灯片的形状树。原生文本、表格和图片记录带有源对象定位和幻灯片号。嵌套组有可用变换时，`pptx_geometry.py` 将位置统一为以幻灯片左上角为原点的 EMU 坐标。

`pptx_text.py` 从段落、占位符和版式中读取标题、列表样式及页码等角色。讲者备注保留段落内的缩进和空行。`reading_order.py` 按可分离的横带或列递归排序，标题占位符优先，同一形状内的段落保持源顺序。演讲者备注、批注及页脚等版式字段在该页正文后输出。

`pptx_tables.py` 读取原生表格的锚点、跨度、单元格文字及图片格信息。`pptx_charts.py` 按系列读取有界的图表缓存，散点图保留各系列的 X、Y，气泡图另保留大小。超出预算或缓存数据不足时，阅读标记指向页图。`pptx_shape_grid.py` 从分组文本框的位置寻找格网，可识别对齐的完整矩形，或由单元格边界拼成且带合并跨度的网格。没有格网证据的组继续按形状读取。SmartArt 通过 `pptx_diagrams.py` 读取关联数据部件的文本层级。图表、SmartArt 的视觉关系可从相应页图核对。

`pptx_document.py` 生成 `document.json`、`view.txt` 和 `line-index.json`，按来源附加兼容性审计与图片清单。图片数据独立保存为 PNG，结构 JSON 通过对象序号与图片清单对应。[图片与 Office 路径](images-and-office.md)

Word 公式按 sourceId 物化。Word 线程内置 [office-math-omml.ts](../../src/office-math-omml.ts) 的 `omml-latex-v4` 将单个 OMML 节点转为 `kind=latex` 阅读表示，覆盖四类分数、前后上下标、根式、定界符、多重积分/求和等运算符及上下限、函数、矩阵、公式数组、重音、上下横线、常见组括号与数学字体样式。根式次数和 n-ary 上下限遵循源隐藏属性；n-ary 上下限以运算符的下标/上标输出，`limLoc` 的取值作为排版偏好记入 layoutNotes，输出中没有 `\limits` / `\nolimits`。Unicode 数学字母数字符号按字体族输出：普通衬线斜体码位输出其基字符（希腊字母为对应命令），粗斜体为 `\boldsymbol{…}`，U+210E 为 `h`，其余字体族保留各自的字体命令，规则见 [数学公式阅读表示](math-readability.md)。矩阵行和单元格对应 LaTeX 的行列分隔。转换使用 OMML 的 transitional/strict namespace，Unicode 符号映射和 TeX 字符转义；中文保存为 UTF-8 `\text{…}`，provenance 列出 amsmath、amssymb 和 Unicode/CJK 字体环境要求。

`convert_omml(source_xml)` 返回 LaTeX、sourceCoverage、limitations、provenance 和节点诊断；诊断含相对节点路径、源 XML、代码与消息。未知结构/属性值、缺少或重复必需参数、意外 XML 文本和尾文本有可见 `\text{[OMML …]}` 标记；未解码 PUA 使用 `\text{[U+XXXX]}`，后代内容保留。此时 `sourceCoverage=partial`，职责保持 unresolved；issue 记录 sourceId、源 locator 和 reading/source XML/layout 恢复入口。run 的 Word 字体上下文、OMML 间距/对齐/尺寸偏好保存在 source XML 和 layoutNotes。`m:r` 或 `m:ctrlPr` 的 `w:rPr` 中，已识别的 Word 2010 `textFill/solidFill/schemeClr` 与 `srgbClr` 作为外观元数据处理；合法颜色值及空填充默认值保留在 source XML，`provenance.wordRunAppearance` 对相同填充 XML 去重并记录全部节点路径，颜色变换、其他填充结构及异常属性/内容仍生成源诊断。全角括号 FF08/FF09 映射为 LaTeX 括号并在 layoutNotes 记录宽度限制，U+0305 重音按源参数范围生成 `\overline{…}`。provenance 明确记录颜色、字体排版未精确重建，correctness 保持未经独立验证。形状特殊的定界符、组字符、边框隐藏/划线及 phantom 尺寸有源诊断和占位。

内置 `omml-recursive-text-v2` 同时提供单独 `source-text` 表示，递归表示分数、上下标、根式、函数、定界符、矩阵、公式数组与运算符；未知结构带 `[OMML …]` 标记保留后代文本，缺少必需子节点与未解码 PUA 也有可见标记。该表示的 `kind=text`，provenance 记录其线性结构近似和未重建字体/排版；转换错误或已标记的数学错误使用同源文本恢复。

Word 公式转换器按来源对象保存 LaTeX、递归文本和诊断。图内 OLE 保留静态预览与对象盘点，包含的文本框仍提取为独立 story。

## Word 公式与二进制源证据

嵌入公式由 `word_mtef.py` 和 `word_mtef_v3.py` 静态读取 CFB 的 Equation Native 流。v5 独立 options byte 与 v3 tag 高位 options 使用不同解码器，统一为有界结构记录后生成 LaTeX。未知记录、模板、专用参数、字符编码及未解释尾部都有 byte offset 诊断；源包 part、stream 起始位置、MTEF/对象摘要和字体元数据记录于 `embeddedMath` / provenance。缺省或未识别的 ProgID 通过有界 CFB metadata 盘点实际 Equation Native 流、root CLSID 和结构化 CompObj ProgID；存在 Equation Native 才进入数学解码，无数学证据的对象以 `embeddedObjects` 和 `EMBEDDED_OBJECT_UNINTERPRETED` 保留类型事实及预览，原始载荷仍进入 `embeddedSources`。部分 LaTeX 的源位置携带 data/recovery 和已有 preview 引用。

标准 WMF 的静态预览验证 header、声明长度、最多 100000 条有界 record、最大 record 长度和 EOF。EOF 后位于声明长度内外的全零 padding 合计至多 1 MiB，字节数记录于 provenance；源摘要覆盖原字节。具有单一正逻辑 window extent 的 WMF 加上确定性 placeable wrapper 后由已有 Windows Pillow renderer 光栅化，长边请求为 1024 像素并先受图片像素/尺寸预算约束。显式或隐式原点在首次绘制后固定；敏感操作按低字节识别，窗口、escape 与 EOF 要求规范函数号。窗口切换、viewport/map-mode 改写、恢复/翻转映射、无法证明的 frame、非 comment escape 和矛盾 record 仍保留对象级诊断。`wmf-window-logical-units` 与 `logicalBounds` 记录逻辑边界，标准 WMF 不生成物理 DPI 证据。图片解码失败详情记录可识别格式、内容类型、源字节数/摘要及 identify/decode 阶段。

`word_axmath.py` 解码受测 AxMath Contents 私有记录；递归槽位中途失败时保留已解析行和缺槽标记。`word_legacy` 盘点 CFB 的 ObjectPool 存储与数据流，静态读取 Equation Native 及由结构化 CompObj ProgID 确认的 AxMath Contents，并通过 `read_pieces`、`word_binary_fields.py` 和 `word_binary_styles.py` 建立原始主 story 字段证据。字段映射按 PlcfldMom CP、活动 CLX/PCD、CHPX BTE/FKP 与已识别直接 SPRM 逐层验证，再由 `sprmCPicLocation` 关联 ObjectPool 存储；零 PCD.PRM、控制符完整性、边界和预算均参与映射准入。字段数、CHPX 页缓存与累计 Equation Native 字节预算按条目生效：超出预算的字段保留结构、来源证据与诊断但不绑定，预算内的字段（含已解码公式）保持绑定；主 story 控制符扫描按已证明的字符前缀分段生效，起点在该前缀之后的字段同样只失去自身绑定，而前缀内出现未列出的控制符、嵌套深度、PlcfldMom 记录数与 CLX 结构错误仍使整份文档的字段候选全部不绑定。`maxWordFieldRecords` 取字段预算的 3 倍，`maxWordFieldPieceVisits` 与字段样式的 `maxWordFieldVisibilityWork` 按活主 story 字符数派生，样式格式页缓存缺省 20000；这些预算按条（按需新页）降级，不使已绑定字段失效。有效范围内的 `sprmCHpsBi`、段落右/左/首行缩进属性不改变对象身份并纳入解析 profile；`sprmPDyaLineSpacing` 的 4 字节操作数经共享 `parse_lspd_operand` 校验 dyaLine 与 fMultLinespace 边界并记录行距模式，EQ 显示 profile 与保存结果准入共用该校验。字段样式分析有界读取 STSH、PAPX 和 CHPX，只接受 profile 覆盖的属性及无冲突的样式/直接可见性状态；dirty/edited/locked 作为保存结果状态记录，不作 freshness 或 pixel visibility 证明；超出范围、结构不明或预算耗尽的字段保持 `not-established` 并带诊断。

`word_prepare_doc` 先重新核对原始字段映射和准入。OLE 字段核对完整 Equation Native；EQ 字段核对从原 CP、字体和字符格式重新生成的指令及样式摘要，语法 partial 的已准入 EQ 也可保存位置书签。该副本写入器仅接受 CFB v3 regular WordDocument/Table streams，把 `SttbfBkmk`、`PlcfBkf`、`PlcfBkl` 追加到 Table 并更新 bookmark FIB 项；FAT 不足时按需追加 FAT 扇区并在头部 DIFAT 数组或 DIFAT 扇区中登记，必要时追加 DIFAT 扇区并更新头部 FAT/DIFAT 计数字段，逐流验证除允许的 Table/FIB 改动外内容保持一致；原 DOC 不被修改。旧书签端点与候选边界 tie 时逐字段跳过；其它格式或结构无法安全扩展时返回 unavailable metadata，由主机使用原件进行归一化。

`word_binary` 操作可在 DOC 归一化不可用时生成原始 DOC 图，也可由 `binary/` 路线独立触发，`word_binary.py` 从 FIB/CLX 读取原始主 story 文本。OLE 字段公式在 source hash 匹配、字段映射为 `mapped`、准入为 `accepted`，且分隔符后的缓存范围恰为一个 U+0001 时进入该图正文。无缓存分隔符的顶层 EQ 以原 CP、指令及字符格式证据单独准入，完整静态解释生成公式，partial 语法保留未解析标记；嵌套子字段不重复投影。域指令不执行，未映射/未准入对象保持未解析。CP 和 WordDocument 流字节来源进入 locator，保存结果按正文范围输出。其它格式、隐藏/删除文本和其它 story 不由此静态读取路径解析，压缩非 ASCII 字节及未解释控制字符保留显式标记。该图使用 Word graph manifest；主机另存其 artifact 身份，与归一化图和 legacy inventory 分开。

归一化后的 DOCX 与原始盘点及 preparation metadata 交给 Node 读取线程时，`word-original-fields.ts` 按唯一书签名/id 对，在 main-document body 的同一直接段落子节点范围内绑定单个直接 `oMath`。EQ 还可在明确空范围内创建来源字段对象，保留静态公式或 unresolved 责任；可忽略的空格式 run 限于已识别格式属性。空范围新增 EQ 对象时，通过独立索引检查已有字段的跨节点区间，并拒绝嵌于其它字段的位置；新对象按 XML 位置并入段落，索引、查询和合并计入工作预算。`oMathPara`、额外实质节点、非 body 段落、重复边界或不唯一原字段不会被替换，对应 normalized 内容维持原来的 reading 表示。成功对象保留 normalized locator 并附原字段 locator；provenance 记录原字段、原/副本/归一化摘要、公式流或 EQ 指令摘要以及验证书签信息。阅读仍不证明公式 freshness、像素可见性或全篇语义等价。

原始 DOC 的 QUOTE 单字符图片结果由 `word_binary_pictures.py` 验证 PICF、OfficeArt、主显示 pib 和内嵌 PNG；原始字段盘点保留 Data 流范围、源像素摘要与有界载荷。`word_field_pictures.py` 复核字节身份和准入状态后发布静态预览。准备副本的 `dshPic_` 书签保留原始图片身份；归一化绑定只接受唯一可见零字节媒体对象，保留完整 QUOTE 保存结果结构时还验证 separate/drawing/end 与父字段的一致性。原始图片、normalized XML 和输出资产分别保留，媒体空文件诊断不被删除；未建立来源可见性的图片不进入正文。像素不被解释为文字或公式。

Word health 指纹包含上述解码器、OMML 转换器、`latex_readability.py`、`symbol_maps.py` 及原有 Word 模块内容摘要。内置转换器的 `sourceCoverage=accounted` 表示结构记录已处理，正确性和视觉匹配仍未独立核验。MTEF 模板槽位以实际格式记录和公共 MathType 样本校验；版本3/5的选择器、参数位与字符空间分别解释。

## 阅读序列化

`serialize_slides` 输出逐页的 `[Slide N]` 标记，空页带有指向该页图像的提示。内容块记录源对象引用、页号、可用的边界框和内容层，标记块带 `generated: true`。表格和图片先以对象引用占位，宿主生成可打开的资源路径并重算行映射。阅读与导出复用同一投影。

测试入口包括 [worker 测试](../../worker/tests/)、[资源读取测试](../../test/resources-v4.test.js)和[进程管理测试](../../test/supervisor.test.js)。
