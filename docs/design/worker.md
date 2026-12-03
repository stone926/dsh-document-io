# 文档 worker 设计决策

操作、输入预算与产物合同见 [Worker 与解析](../modules/worker-and-parsing.md)。

## 请求隔离与产物写入

- Node 子进程使用独立的标准输入、输出和错误管道。`serveWorker` 检查请求字节数、操作标识和协议版本，宿主监督器检查应答边界及请求标识。较大的 Office 应答经私有目录内的 JSON 产物传递。实现见 [node-worker-server.ts](../../src/node-worker-server.ts)、[worker-supervisor.ts](../../src/worker-supervisor.ts) 和 [office-result.ts](../../src/office-result.ts)。
- 已报告的资源耗尽可携带 `retireWorker`，监督器在处理下一项任务前关闭该进程。进程在应答前退出时，监督器报告 `DOCUMENT_WORKER_CRASH` 并允许重试。Word 读取线程的堆上限错误由读取器单独识别。实现见 [worker-supervisor.ts](../../src/worker-supervisor.ts) 和 [word-reader.ts](../../src/word-reader.ts)。
- `WorkerSupervisor` 持有自己启动的进程句柄，取消、超时和服务关闭时终止该进程。在 POSIX 平台通过分离的进程组终止子进程。在 Windows 上，Office worker 直接终止已监督的进程。实现见 [worker-supervisor.ts](../../src/worker-supervisor.ts) 和 [office-worker-client.ts](../../src/office-worker-client.ts)。
- 原始 DOC 图按属性和列表记录编码为 UTF-8。逐批写入同时消耗产物预算并计算摘要，写完的临时文件才替换目标。宿主验证清单所列的图和图片资产，并以内容摘要绑定后续读取。实现见 [doc-binary-artifacts.ts](../../src/doc-binary-artifacts.ts) 和 [digest-file.ts](../../src/digest-file.ts)。

## 容器事实与幻灯片阅读

- 准备旧 CFB 副本时，只有分配图能证明最后缺少的字节属于未使用的扇区填充，才补齐这些字节。分配表和目录项必须在完整、无别名的可达图中各有所有者，准备过程拒绝冗余分配表；副本仍进入常规检查。规范依据为 [MS-CFB §2.2–2.6、§4.3](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/965e60b4-0a45-4bc9-8a3d-56495a0187ca)。
- PPT 增量保存会留下不再引用的旧幻灯片。沿编辑链从最新版本向前建立 persist 映射，同一 ID 取最新记录，再以活动 DocumentContainer 的幻灯片列表确定源序。页预算以内核对页结构和隐藏状态，后续活动引用只计数，使预算内的已核对映射仍可用于读取。规范依据为 MS-PPT §2.1.2、§2.3.2–2.3.5、§2.4.14.3、§2.4.14.5、§2.6.6，参见 [MS-PPT 格式规范](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/1fc22d56-28f9-4818-bd45-67c2bf721ccf) 和 [MS-PPT 记录说明](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/10dc4455-c5d8-4720-8646-8cde8644a040)。
- PPTX 按主部件的关系列表定位所选幻灯片，保留原 OPC 部件名和源页号。单页请求可以独立读取其版式、媒体和图表。实现见 [pptx-package.ts](../../src/pptx-package.ts) 和 [pptx-parser.ts](../../src/pptx-parser.ts)。
- 兼容分支按作用域内的命名空间 URI 和内容选择。空公式、OLE 预览和可读原生形状分别保留可用表示和诊断。实现见 [pptx-compat.ts](../../src/pptx-compat.ts)。
- 嵌套组的预览坐标保留中间结果的小数部分，变换到最终空间后才量化为整数 EMU。中间坐标过早舍入可能把最终可见的宽度或高度压到零。阅读排序在物体边缘轻微接触或交叠时保留分栏能力，跨版心形状分隔上下区域并分别重算列。表格采用完整边界判断普通文本是否属于某个空格；对于带不可见留白的公式框，还有受尺寸限制的中心点规则。全页先计算候选关系再合并，避免处理顺序决定重叠表格和多候选单元格的取舍。实现见 [pptx-compat.ts](../../src/pptx-compat.ts)、[pptx-reading-order.ts](../../src/pptx-reading-order.ts) 和 [pptx-table-fill.ts](../../src/pptx-table-fill.ts)。

## Word 字段与图片证据

- MS-DOC 把 `sprmCFFldVanish` 定义为布尔字符属性，`0x00` 表示关闭。LibreOffice 的 WW8 导入函数会在遇到此属性时跳过文字。验证普通正文范围、字段边界和格式记录的引用后，在私有转换副本中去掉显式关闭的操作，可保留原有文本和其他字符属性。归一化和布局 PDF 共用这份准备逻辑。[MS-DOC 字符属性](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/7022285b-9621-42e9-ad4d-4e02c115ef18) · [LibreOffice `Read_FieldVanish`](https://github.com/LibreOffice/core/blob/master/sw/source/filter/ww8/ww8par5.cxx#L3416)
- 字段身份来自活动 CLX 文本及其 `PlcfldMom`、CHPX 和直接属性。`PRIVATE`、`XE` 等控制符可能未列入字段表并改变表内字段的实际深度，因此需要先验证主 story 的控制符序列。会影响整篇结构的冲突使映射失效，局部预算则保留其他已证实的绑定。字段自身的格式与缓存结果的准入分别判定，`dirty`、`edited`、`locked` 保留为保存和重算状态。`UpxChpx` 与直接 CHPX 使用各自的属性白名单，因为样式不能携带某些直接身份和修订属性。细节与 MS-DOC 字段、属性顺序及 FKP 规范链接见 [Word 源图](../modules/word-source-graph.md)、[doc-fields.ts](../../src/doc-fields.ts) 和 [doc-styles.ts](../../src/doc-styles.ts)。
- `sprmCPicLocation` 的含义随已验证的字符和标志而定。普通内联图、二进制数据和 OLE 分隔符使用不同证据。内联图仅在已绑定的 Data 偏移读取 PICF 和 OfficeArt，返回唯一内嵌 PNG 的精确字节和摘要，避免把相似字节、延迟 BLIP 或对象存储顺序误认为当前字段的像素。内联 BLIP 属性按 `rgfb` 条目顺序消耗记录。规范依据为 MS-DOC §2.9.190、§2.9.192，MS-ODRAW §2.2.9、§2.2.11、§2.2.14–15、§2.2.28、§2.2.32、§2.2.40、§2.3.7.7、§2.3.8.6、§2.3.9/10/11/12.6、§2.3.23.5/17，以及 [PNG 第三版 §5、§9–10、§11.2、§11.3.2.5、§11.3.4.3](https://www.w3.org/TR/png-3/)。
- DOC 书签副本通过来源字段定位建立跨归一化的身份。先验证 CFB 目录顺序和独占分配，再扩展 Table 流。规范以 UTF-16 单元长度及每个单元的简单大写排序，代理单元保持自身。Node 的单 UTF-16 单元大写直接参与比较，希腊扩展字符的简单大写例外按 UnicodeData 处理，其余展开字符保留原单元。FAT 和 DIFAT 按需要追加，使所有新扇区具有可核对的分配条目。参见 [MS-CFB §2.6.4](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/d30e462c-5f8a-435b-9c4c-cc0b9ea89956)、[UnicodeData 16.0](https://www.unicode.org/Public/16.0.0/ucd/UnicodeData.txt) 和 [Word 源图](../modules/word-source-graph.md)。
- 标准 WMF 没有物理边界和 DPI，确定性的 placeable wrapper 只表达验证过的逻辑窗口。初始原点只能在绘制前确定，敏感播放记录先按低字节识别，避免高字节别名绕过窗口和 escape 限制。带物理边界的 WMF/EMF 以源标头为尺寸依据，使栅格化规划独立于解码器对象的内部布局。先规划实际载入尺寸可以避免放大默认栅格，并在计算 DPI 时补偿可能产生一像素偏差的浮点舍入。相关依据见 [MS-WMF 规范](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-wmf/) 和 [图片与 Office 路径](../modules/images-and-office.md)。

## 公式转换与词法边界

- OMML 声明布局偏好时保留源证据；上下限仍附着于相应运算符，隐藏的槽位仍遍历诊断。上下横线须区分缺少 `barPr` 和已有 `barPr` 但缺少 `pos` 的两个默认值，phantom 缺少 `show` 时底式可见。非数学 run 属性可提供字体或外观证据，陌生的子节点继续显式诊断。依据为 ISO/IEC 29500-1 §22.1、§22.1.2.8、§22.1.2.84、§22.1.2.95 及 MS-DOCX 的 `CT_FillTextEffect`、`CT_SolidColorFillProperties`、`CT_SchemeColor`，参见 [Open XML SDK Office Math 参考](https://learn.microsoft.com/dotnet/api/documentformat.openxml.math)。
- 字体绑定以字符的源字体槽及锁定字表为依据，普通 Unicode 标量和字体私有编码分别处理。Word 的 `rFonts` 取槽依据 MS-OI29500 §2.1.88，DrawingML 的 `a:sym` 只作用于其适用的符号字符，同行的拉丁字符仍用自身声明。技术部件字形保留各自的 Unicode 部件，完整括号或积分符号有自己的结构证据。不同载体共用同一份 JSON 字表。字表及资料归属见 [第三方声明](../../THIRD_PARTY_NOTICES.md)。
- 转换器只整理其已知的 TeX 词法结构。空组可能是宏参数、控制词终止符或脚标基底的一部分；只在已知无参数命令和安全的后继字符处精简。Unicode 引擎可以把组合符等字符定义为控制词字母，因此后继 Unicode 标量保留终止边界。样式组保护字体作用域和脚标附着，连排数字仍保留脚标分组以便阅读。PPTX 公式末尾删掉完整的控制间距令牌，避免孤立反斜杠转义数学闭符。细节见 [数学公式阅读表示](../modules/math-readability.md)。
- 原始 DOC 的嵌套 EQ 子字段只在其语法能完整留在祖先的字面参数内时拼合。子字段及字体编码字符均不能补足父指令的关键字，源 `CSymbol` 字符作为转义字面量保留其同一 CP。`\o` 表达字符框叠放，只有源字符样式能建立上下标含义。实现见 [doc-eq.ts](../../src/doc-eq.ts) 和 [word-eq.ts](../../src/word-eq.ts)。
- MTEF v5 的未来记录只有在声明字节长度的后继是可识别记录起点时才按长度跳过。这样连续未来记录仍可分别保留损失范围和摘要，没有可用边界的记录则从其自身偏移中断。纯零尾部独立保留，不计入已解析记录。当前 MathType 文件和公开公式样本的上下限顺序是先下后上，存在位 `0x10` 和 `0x20`，与早期表格中的槽位说明有差异。v3 上下限顺序同样以真实样本和 LibreOffice 的 `nPart` 处理为依据，MT Extra 的 `U+22EF`、`U+2218`、`U+2229`、`U+222A` 以该实现在 `LookupChar` / `HandleChar` 中的解释为交叉证据，其他字体位置需要各自的编码证据。格式资料见 [Wiris MTEF v5](https://docs.wiris.com/en_US/mathtype-mtef-v5-mathtype-40-and-later) 和 [Design Science MTEF v3 归档](https://github.com/scottprahl/rtf2latex/blob/master/doc/web/MTEF3.html)。
- AxMath 私有语法来自记录与已保存静态预览的交叉核对。显式 Unicode 字段独立于路径轮廓和旧字形库索引。未知记录没有声明负载长度，所以只在零子记录和下一个合法标记能共同界定记录头时跳过；不同设置长度或版本让解码保留未解释字节。实现见 [word-axmath.ts](../../src/word-axmath.ts)。

## 验证资料

- 工作簿合成夹具直接生成 OOXML 公式与缓存元素 `v`。有值、空值和缺失分别作为可重复输入，读取器可独立检验三类状态。实现见 [fixture-workbook.mjs](../../scripts/fixture-workbook.mjs)。
- 私有真实语料由测试按格式、长度与 SHA-256 匹配，避免保存其路径或名称。独立的 CFB、字段 PLC、CHPX、PICF/OfficeArt 和 PNG 夹具写入器用源偏移和完整流对照检验准备副本，避免以生产解析器的同一套假设生成输入。MTEF v5 的 347 字节公式夹具保存从 Word 公式对象提取的 DSMT6 记录，偏移 12 的 102 号记录带 41 字节 `TeX Input Language` 预览，以验证其后的公式仍可解码。参见 [开发验证与发布边界](../modules/development-and-packaging.md) 和 [Node 测试](../../test)。
