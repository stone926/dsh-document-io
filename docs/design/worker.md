# Python worker 设计决策

操作、输入预算与产物合同见 [Worker 与解析](../modules/worker-and-parsing.md)。

## 请求隔离与产物写入

- JSONL 响应使用独立复制的 stdout 描述符。进程的普通 stdout 转到 stderr，使原生库和按需导入的模块写出的内容无法混入响应帧。成功的 Word 请求完成后回收不可达循环，回收异常遵循已经形成的回复结果。实现见 [请求循环](../../worker/dsh_document_worker/__main__.py)。
- 内存分配失败描述的是本次进程状态。错误沿异常因果链识别，避免可选解析步骤把它当作来源缺陷或局部内容缺失。回复先携带 `retireWorker`，因为进程退出事件可能在最后一帧之后才到达，宿主届时可能已经准备发送下一项请求。失败帧刷新后退出，新请求使用新进程。分类与宿主记录规则见 [输入校验与错误语义](../modules/validation-and-errors.md) 和 [Worker 与解析](../modules/worker-and-parsing.md)。
- Windows worker 把自己置于匿名、不可继承的 Job Object，设置 `JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE`，并让自身持有句柄直到退出，以使随进程关闭的句柄回收仍属该作业的子进程。其他平台通过检查自身是否为进程组组长确认进程组所有权。此边界只涉及进程生命周期。实现见 [process_owner.py](../../worker/dsh_document_worker/process_owner.py)。
- 原始 DOC 图以顶层属性及列表记录为单位调用 C JSON 编码器，避免一次分配整张图的字符串，也避免逐个标点和标量经过 Python 的迭代开销。长 XML 字符串的 UTF-8 编码仍分片，按输出字节更新摘要和预算，完整写入的临时文件才替换目标。实现见 [word_artifacts.py](../../worker/dsh_document_worker/word_artifacts.py)。

## 容器事实与幻灯片阅读

- 准备旧 CFB 副本时，只有分配图能证明最后缺少的字节属于未使用的扇区填充，才补齐这些字节。分配表和目录项必须在完整、无别名的可达图中各有所有者，准备过程拒绝冗余分配表；副本仍进入常规检查。规范依据为 [MS-CFB §2.2–2.6、§4.3](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/965e60b4-0a45-4bc9-8a3d-56495a0187ca)。
- PPT 增量保存会留下不再引用的旧幻灯片。沿编辑链从最新版本向前建立 persist 映射，同一 ID 取最新记录，再以活动 DocumentContainer 的幻灯片列表确定源序。页预算以内核对页结构和隐藏状态，后续活动引用只计数，使预算内的已核对映射仍可用于读取。规范依据为 MS-PPT §2.1.2、§2.3.2–2.3.5、§2.4.14.3、§2.4.14.5、§2.6.6，参见 [MS-PPT 格式规范](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/1fc22d56-28f9-4818-bd45-67c2bf721ccf) 和 [MS-PPT 记录说明](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/10dc4455-c5d8-4720-8646-8cde8644a040)。
- PPTX 使用源关系解析有序幻灯片，绕开 `python-pptx` 的 `Presentation.slides` 对部件名的重编号，使输出仍指向原 OPC 部件。包复制为输出写入独立的 ZIP 条目元数据，保留源条目的 header offset 供后续读取。实现见 [pptx_reader.py](../../worker/dsh_document_worker/pptx_reader.py) 和 [pptx_compat.py](../../worker/dsh_document_worker/pptx_compat.py)。
- `python-pptx` 的形状遍历不会深入 `mc:AlternateContent`，因此在私有副本上展开兼容分支，让可读形状进入正常的提取路径。`Requires` 按分支作用域解析命名空间 URI，保证同一 URI 的不同前缀得到一致选择，避免未知扩展抢占可读分支。OLE 预览在排除未选 Choice 后、分支展开前替换，保留适用的 Fallback 预览；生成标记在展开后写入，使诊断文字不影响分支取舍。一个已脱离 lxml 树的元素仍可能关联原文档，因此只有其祖先链仍连到幻灯片根时才登记替换。参见 [pptx_compat.py](../../worker/dsh_document_worker/pptx_compat.py) 和 [Open XML 兼容标记](https://learn.microsoft.com/en-us/office/open-xml/general/introduction-to-markup-compatibility)。
- 嵌套组的预览坐标保留中间结果的小数部分，变换到最终空间后才量化为整数 EMU。中间坐标过早舍入可能把最终可见的宽度或高度压到零。阅读排序在物体边缘轻微接触或交叠时保留分栏能力，跨版心形状分隔上下区域并分别重算列。表格采用完整边界判断普通文本是否属于某个空格；对于带不可见留白的公式框，还有受尺寸限制的中心点规则。全页先计算候选关系再合并，避免处理顺序决定重叠表格和多候选单元格的取舍。实现见 [pptx_compat.py](../../worker/dsh_document_worker/pptx_compat.py)、[reading_order.py](../../worker/dsh_document_worker/reading_order.py) 和 [pptx_table_fill.py](../../worker/dsh_document_worker/pptx_table_fill.py)。

## Word 字段与图片证据

- 字段身份来自活动 CLX 文本及其 `PlcfldMom`、CHPX 和直接属性。`PRIVATE`、`XE` 等控制符可能未列入字段表并改变表内字段的实际深度，因此需要先验证主 story 的控制符序列。会影响整篇结构的冲突使映射失效，局部预算则保留其他已证实的绑定。字段自身的格式与缓存结果的准入分别判定，`dirty`、`edited`、`locked` 保留为保存和重算状态。`UpxChpx` 与直接 CHPX 使用各自的属性白名单，因为样式不能携带某些直接身份和修订属性。细节与 MS-DOC 字段、属性顺序及 FKP 规范链接见 [Word 源图](../modules/word-source-graph.md)、[word_binary_fields.py](../../worker/dsh_document_worker/word_binary_fields.py) 和 [word_binary_styles.py](../../worker/dsh_document_worker/word_binary_styles.py)。
- `sprmCPicLocation` 的含义随已验证的字符和标志而定。普通内联图、二进制数据和 OLE 分隔符使用不同证据。内联图仅在已绑定的 Data 偏移读取 PICF 和 OfficeArt，返回唯一内嵌 PNG 的精确字节和摘要，避免把相似字节、延迟 BLIP 或对象存储顺序误认为当前字段的像素。内联 BLIP 属性按 `rgfb` 条目顺序消耗记录。规范依据为 MS-DOC §2.9.190、§2.9.192，MS-ODRAW §2.2.9、§2.2.11、§2.2.14–15、§2.2.28、§2.2.32、§2.2.40、§2.3.7.7、§2.3.8.6、§2.3.9/10/11/12.6、§2.3.23.5/17，以及 [PNG 第三版 §5、§9–10、§11.2、§11.3.2.5、§11.3.4.3](https://www.w3.org/TR/png-3/)。
- DOC 书签副本通过来源字段定位建立跨归一化的身份。先验证 CFB 目录顺序和独占分配，再扩展 Table 流。规范以 UTF-16 单元长度及每个单元的简单大写排序，代理单元保持自身。Python 的完整大写若展开为多个字符，则以 UnicodeData 的简单大写字段为准。支持的 Python Unicode 版本 15.0、15.1 和 16.0 对这组希腊字符例外的映射一致，其余展开字符保持原单元，避免改变名称长度或误判同级名称冲突。FAT 和 DIFAT 按需要追加，使所有新扇区具有可核对的分配条目。参见 [MS-CFB §2.6.4](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/d30e462c-5f8a-435b-9c4c-cc0b9ea89956)、[UnicodeData 16.0](https://www.unicode.org/Public/16.0.0/ucd/UnicodeData.txt) 和 [Word 源图](../modules/word-source-graph.md)。
- 标准 WMF 没有物理边界和 DPI，确定性的 placeable wrapper 只表达验证过的逻辑窗口。初始原点只能在绘制前确定，敏感播放记录先按低字节识别，避免高字节别名绕过窗口和 escape 限制。带物理边界的 WMF/EMF 以源标头为尺寸依据，使 Node 和 worker 的规划独立于解码器对象的内部布局。先规划实际载入尺寸可以避免放大默认栅格，并在计算 DPI 时补偿可能产生一像素偏差的浮点舍入。相关依据见 [MS-WMF 规范](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-wmf/) 和 [图片与 Office 路径](../modules/images-and-office.md)。

## 公式转换与词法边界

- OMML 声明布局偏好时保留源证据；上下限仍附着于相应运算符，隐藏的槽位仍遍历诊断。上下横线须区分缺少 `barPr` 和已有 `barPr` 但缺少 `pos` 的两个默认值，phantom 缺少 `show` 时底式可见。非数学 run 属性可提供字体或外观证据，陌生的子节点继续显式诊断。依据为 ISO/IEC 29500-1 §22.1、§22.1.2.8、§22.1.2.84、§22.1.2.95 及 MS-DOCX 的 `CT_FillTextEffect`、`CT_SolidColorFillProperties`、`CT_SchemeColor`，参见 [Open XML SDK Office Math 参考](https://learn.microsoft.com/dotnet/api/documentformat.openxml.math)。
- 字体绑定以字符的源字体槽及锁定字表为依据，普通 Unicode 标量和字体私有编码分别处理。Word 的 `rFonts` 取槽依据 MS-OI29500 §2.1.88，DrawingML 的 `a:sym` 只作用于其适用的符号字符，同行的拉丁字符仍用自身声明。技术部件字形保留各自的 Unicode 部件，完整括号或积分符号有自己的结构证据。不同载体共用同一份 JSON 字表。字表及资料归属见 [第三方声明](../../THIRD_PARTY_NOTICES.md)。
- 转换器只整理其已知的 TeX 词法结构。空组可能是宏参数、控制词终止符或脚标基底的一部分；只在已知无参数命令和安全的后继字符处精简。Unicode 引擎可以把组合符等字符定义为控制词字母，因此后继 Unicode 标量保留终止边界。样式组保护字体作用域和脚标附着，连排数字仍保留脚标分组以便阅读。PPTX 公式末尾删掉完整的控制间距令牌，避免孤立反斜杠转义数学闭符。细节见 [数学公式阅读表示](../modules/math-readability.md)。
- 原始 DOC 的嵌套 EQ 子字段只在其语法能完整留在祖先的字面参数内时拼合。子字段及字体编码字符均不能补足父指令的关键字，源 `CSymbol` 字符作为转义字面量保留其同一 CP。`\o` 表达字符框叠放，只有源字符样式能建立上下标含义。实现见 [word_binary_eq.py](../../worker/dsh_document_worker/word_binary_eq.py) 和 [word_eq.py](../../worker/dsh_document_worker/word_eq.py)。
- MTEF v5 的未来记录只有在声明字节长度的后继是可识别记录起点时才按长度跳过。这样连续未来记录仍可分别保留损失范围和摘要，没有可用边界的记录则从其自身偏移中断。纯零尾部独立保留，不计入已解析记录。当前 MathType 文件和公开公式样本的上下限顺序是先下后上，存在位 `0x10` 和 `0x20`，与早期表格中的槽位说明有差异。v3 上下限顺序同样以真实样本和 LibreOffice 的 `nPart` 处理为依据，MT Extra 的 `U+22EF`、`U+2218`、`U+2229`、`U+222A` 以该实现在 `LookupChar` / `HandleChar` 中的解释为交叉证据，其他字体位置需要各自的编码证据。格式资料见 [Wiris MTEF v5](https://docs.wiris.com/en_US/mathtype-mtef-v5-mathtype-40-and-later) 和 [Design Science MTEF v3 归档](https://github.com/scottprahl/rtf2latex/blob/master/doc/web/MTEF3.html)。
- AxMath 私有语法来自记录与已保存静态预览的交叉核对。显式 Unicode 字段独立于路径轮廓和旧字形库索引。未知记录没有声明负载长度，所以只在零子记录和下一个合法标记能共同界定记录头时跳过；不同设置长度或版本让解码保留未解释字节。实现见 [word_axmath.py](../../worker/dsh_document_worker/word_axmath.py)。

## 验证资料

- 工作簿合成夹具由 openpyxl 编写公式，再控制缓存元素 `v` 为有值、为空或缺失。夹具生成器不依赖表格应用计算，才能分别检验读取器对三类状态的解释。实现见 [generate-fixtures.py](../../scripts/generate-fixtures.py)。
- 私有真实语料由测试按格式、长度与 SHA-256 匹配，避免保存其路径或名称。独立的 CFB、字段 PLC、CHPX、PICF/OfficeArt 和 PNG 夹具写入器用源偏移和完整流对照检验准备副本，避免以生产解析器的同一套假设生成输入。MTEF v5 的 347 字节公式夹具保存从 Word 公式对象提取的 DSMT6 记录，偏移 12 的 102 号记录带 41 字节 `TeX Input Language` 预览，以验证其后的公式仍可解码。参见 [开发验证与发布边界](../modules/development-and-packaging.md) 和 [worker/tests](../../worker/tests)。
