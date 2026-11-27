# 格式解析与来源证据

## 容器和输入边界

- 内容探测只需有界的容器元数据。ZIP 先看中央目录名称来区分 EPUB 等容器，识别为 EPUB 后才应用该格式的严格准入。ZIP 成员按声明长度限制实际解压，再核对长度和 CRC。声明为空的 deflate 成员也接受最终长度核对。Office 的 CFB 短尾填充由 worker 在有结构证明时处理，在私有转换输入中完成。[电子书容器](../modules/ebooks.md) · [Worker 与解析](../modules/worker-and-parsing.md)
- 包内关系作为 URI 解析一次，解析后的成员名保留字面百分号。ZIP 中标为 UTF-8 的名称严格解码，其余名称使用默认 CP437 或经 CRC 核对的 Unicode Path extra field。缺少该字段时才探索有界的编码候选，实际引用只能选中一个物理成员。电子书静态处理保留本包样式和资源，CSS、SVG 与 XML 的验证边界防止引入包外数据。[电子书](../modules/ebooks.md)
- MOBI 在第三方入口前按记录和字典预算验证实际展开，因为 V8 heap 上限不覆盖原生缓冲分配。MOBI6 位置针对合并后的原始字节序列，KF8 位置针对各片段的字节起始。上游公开 spine 只提供章节坐标，正文、CSS 和 SVG 从同一份有界的验证记录读取，避免资源重写影响 HTML 或位置。`textLength` 同时容纳将主 HTML flow 或全部 flow 计入长度的生产者。保留完整尾部 flow 和跨记录 UTF-8 验证，让可读位置继续对应原书。[电子书原始文本](../modules/ebooks.md)
- CFB 类型由根目录下不区分大小写的主流名称决定。读取只需要 header、FAT/DIFAT 和 directory stream。限定 FAT 链、目录链的步数可以终止环，目录 sibling tree 的节点只接受先到达的 storage，文件外扇区不提供分配表证据。CFB 名称字段以 UTF-16LE 记录，长度包含终止码元，字段中的 BOM 是字符。[Worker 与解析](../modules/worker-and-parsing.md)
- ZIP 允许流式写入的小成员用普通中央目录尺寸、局部 ZIP64 版本及零占位，成员字节范围以校验后的记录为准。数据描述符签名可能恰好等于 CRC，不能只靠首个四字节判断。物理成员名可能含字面的 `%`，编码的路径分隔符保持无效。[工作簿与表格](../modules/workbooks-and-grids.md)

## 依据可验证的格式证据恢复阅读

- 原生 PDF 按物理页与页内几何保留字形。只有同行的连续位置充分证明横向次序时才调整错序绘制的独立 font run，因为对象内逆序仍可能表达竖排或双向文字。边界处保留在原文和视觉上都是邻居的间距，忽略移位跳转时 PDFium 生成的空格。[PDF 原生文字](../modules/resources-and-reading.md#pdf-原生文字)
- Word 归一化保留独立的源图及位置证据。原 DOC 字段通过预先写入转换副本且在转换结果中唯一配对的书签绑定。公式相似、文本相邻和候选顺序不足以证明来自同一字段。证明成立仍保留转换后位置和原字段位置。书签位于跨段字段时，要通过字段源区间另行核对。[Word 源图](../modules/word-source-graph.md)
- Word 样式和编号只表达能从源规则推出的结果。样式 toggle 与直接值分开处理，主题字体和直接字体各有明确覆盖位置。字段内无法解码的符号留可见占位，使转换结果保持 partial。编号按 ECMA-376 的相应规则处理，例如 §17.18.59 的字母重复。该节未指定十到十九的中文数词是否写出前导“一”，读取采用“一十”等形式，并把这个选择记录在生成编号的 provenance 中。[Word 源图](../modules/word-source-graph.md) · [数学公式阅读](../modules/math-readability.md)
- 字符表只匹配已声明的确切字体别名，避免把所在机器的已安装字体推断为来源。Node 与 Python 以相同的键顺序、分隔空格和 UTF-8 字节核对同一份字表摘要。XLSX 日期使用实际格式的数字节，第四节用于文字。ISO 29500 §18.8.30 留给地区决定的 CJK 预设日期样式在缺少显式格式时仍保留原 ID。共享公式只重写可证明是相对地址的位置，保留三维工作表范围的冒号及 `LOG10(…)` 这样的函数词法。[工作簿与表格](../modules/workbooks-and-grids.md) · [Word 源图](../modules/word-source-graph.md)
- XLSX 样式和共享字符串的归属只由工作簿的 OPC 关系提供证据。只有唯一且可解析的包内目标能决定数值格式或共享文本。少了可解析的部件时，使用默认格式的单元格保留基础类型，有索引的引用则按缺失证据处理。显式关系目标不可用、指向外部或重复时拒绝输入。[工作簿与表格](../modules/workbooks-and-grids.md)
- EPUB XHTML 的空元素语法也适用于 `script`、`style` 和 `div`，在送给 HTML 解析器前处理自闭合写法，使一个空 `script` 不至于吞掉其后的正文。保留引号内属性、注释及 CDATA 的边界。CSS 导入解析只读包内声明的资源，有界处理循环。Ruby 只采用源标注明确表达的注释关系，不因类名或字号推断。[电子书](../modules/ebooks.md)
- XML 输入按未闭合 token 计量，即使 SAX 尚未触发内容事件也能拒绝超限输入。解析器预先声明处理器字段，避免 saxes 安装大量计算属性时触发 V8 字典模式。XLSX 的转义代理对可能跨相邻文本事件或 run，计为一个 Unicode 码点后才保存。[工作簿与表格](../modules/workbooks-and-grids.md)

## 在预算内保留图片和字体证据

- 页图与静态预览由真实格式、来源身份、尺寸和像素预算共同决定。嵌入 SVG 的普通 PNG/JPEG 依赖尽量保留压缩形式，避免中间 PNG 把小 JPEG 放大到 XML 属性限制。EXIF 朝向或动画依赖使用已经验证的快照。只取 SVG 视口时省去已经验证过的依赖字节，避免元数据读取隐式解码依赖。[电子书图片](../modules/ebooks.md) · [图片与 Office](../modules/images-and-office.md)
- APNG 的帧数以原始容器为补充证据，因为 libvips 可能读到首帧却没有报告动画。PPTX 先保留有来源位置的图片清单，主机在必要的正文工件之后给位图分配剩余预算。读到但 PNG 验证失败的字节也要计量，单张图像失败不应把正文挤出预算。[电子书图片](../modules/ebooks.md) · [图片与 Office](../modules/images-and-office.md)
- EPUB 字体还原区分 IDPF 与 Adobe 的键来源。前者对包唯一标识移除 XML 空白后计算 SHA-1，后者使用 OPF 第一个 UUID URN 的大端字节，两个标识可以不同。归档展开与预算校验在变换之前，输出按原声明关联字体。[EPUB 3.3](https://www.w3.org/TR/epub-33/#sec-obfuscation-key) · [电子书字体](../modules/ebooks.md)
