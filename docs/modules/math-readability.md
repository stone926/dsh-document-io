# 数学公式阅读表示

| 职责 | 主要源码 | 代表测试 |
| --- | --- | --- |
| LaTeX 可读性整理与共享 OMML 转换 | [office-math-latex.ts](../../src/office-math-latex.ts)、[office-math-omml.ts](../../src/office-math-omml.ts)、[office-math-omml-properties.ts](../../src/office-math-omml-properties.ts) | [office-math.test.js](../../test/office-math.test.js) |
| Word / PPTX 公式解码（OMML / EQ / MTEF / AxMath） | [word-omml.ts](../../src/word-omml.ts)、[word-omml-text.ts](../../src/word-omml-text.ts)、[word-eq.ts](../../src/word-eq.ts)、[word-mtef.ts](../../src/word-mtef.ts)、[word-mtef-reader.ts](../../src/word-mtef-reader.ts)、[word-mtef-render.ts](../../src/word-mtef-render.ts)、[word-axmath.ts](../../src/word-axmath.ts)、[pptx-ole-math.ts](../../src/pptx-ole-math.ts) | [word-omml.test.js](../../test/word-omml.test.js)、[word-embedded-math.test.js](../../test/word-embedded-math.test.js) |
| 字体绑定符号与 PUA 候选排序 | [symbol-maps.ts](../../src/symbol-maps.ts)、[font-pua.ts](../../src/font-pua.ts)、[font-pua-policy.ts](../../src/font-pua-policy.ts)、[font-pua-diagnostics.ts](../../src/font-pua-diagnostics.ts)、[assets/symbol-maps.json](../../src/assets/symbol-maps.json) | [pdf-native-service.test.js](../../test/pdf-native-service.test.js) |

Node 的 Word OMML 与 DOCX EQ 使用 [office-math-latex.ts](../../src/office-math-latex.ts) 进行 `latex-readability-v3` 整理。PPTX OMML、MTEF v3/v5、AxMath 和原始 DOC EQ 使用 [office-math-latex.ts](../../src/office-math-latex.ts)。两端提供源结构明确的脚标基底、根号索引、定界符生成和 LaTeX 片段整理。EQ 的准入与来源绑定见 [Word 源图](word-source-graph.md)。

Node 的字母分类和 Unicode 规范化使用运行时的 Unicode 数据。Word 读取指纹记录该数据版本。

## 字符串整理

解析器按控制词、转义字符、原始字符段及成对花括号分词。输入上限为 1,000,000 个字符、100,000 个 token、128 层分组。括号不配对、注释、词法控制命令或未列入当前命令集合的宏会使该次整理保留完整输入，并记录 `status=skipped` 及原因。

立即相邻、采用相同 `\mathrm`、`\mathbf` 或 `\boldsymbol` 样式且内容为字母或数字的分组合并。立即相邻的简单 `\text` 分组合并，并保留字面空格及允许的单字符转义。嵌套文本作用域、混合样式、源间距命令和诊断标记构成合并边界。后接下标、上标或撇号的最终分组保持独立，因而 `\mathrm{a}\mathrm{b}_{x}` 整理为 `\mathrm{a}\mathrm{b}_x` 时仍对 `b` 绑定脚标。已识别数学参数内可递归整理。文本命令与带星号的运算符名称参数保持其词法边界，命令和参数之间的普通空白也计入作用域识别。

对明确不接受参数的符号/内建函数命令，在控制词边界已由后续 ASCII 标点、数字、空格、另一个命令或末尾确定时，删除用于分隔控制词的空 `{}`。已列入 `INFIX_SYMBOLS` 的中缀运算符与关系符号后接 ASCII 字母时，将 `{}` 换成由 TeX 控制词扫描器消耗的空格，例如 `z_1\pm{}z_2` 与 `\Leftrightarrow{}a` 分别成为 `z_1\pm z_2` 与 `\Leftrightarrow a`；命令与后续变量仍是独立 token。其他符号后接 ASCII 字母、以及所有符号后接非 ASCII 字符、脚标或撇号时保留 `{}`。例如 `\Delta{}=` 整理为 `\Delta=`，`\Delta{}E`、`\alpha{}ο` 保持原串，`\alpha{}_{x}` 整理为 `\alpha{}_x` 并保留空分组的绑定位置。

`\mathrm` 参数恰由一个已知无参数符号命令及其空终结分组组成时，参数的闭花括号已经提供控制词边界，因此 `\mathrm{\pi{}}` 整理为 `\mathrm{\pi}`。外层字体分组及其脚标基底保留，例如 `{\mathrm{\pi{}}}^{2}` 成为 `{\mathrm{\pi}}^2`；含内部脚标、撇号或其他内容的样式参数，以及 `\text` 内容，仍保留原词法结构。

数学上下标参数恰为单个 ASCII 字母或数字时，移除参数花括号；纯单子分组链一次展开。例如 `z_{1}`、`x^{2}`、`z_{{{1}}}` 分别整理为 `z_1`、`x^2`、`z_1`。紧随参数的普通字符为字母、数字、非 ASCII 字符或小数形式的“点号＋数字”时，最外层花括号保留，避免 `z_{1}2` 变成视觉上容易误读的 `z_12`。多字符、空参数、命令、样式、显式空格或间距、Unicode 和标点脚标保留分组；复合脚标内部可递归整理，例如 `x^{y_{1}}` 变成 `x^{y_1}`。`array`、`alignedat` 的配置参数采用独立语法，含这些环境的输入不应用脚标去括号规则。

源转换器在生成脚标结构时，仅对单个 ASCII 字母或数字基底省略外组，使 `{z}_{1}` 成为 `z_1`；复合基底、已有脚标、命令和空基底仍分组。根号次数为单个 ASCII 字母或数字时生成 `\sqrt[3]{x}` 一类形式；复合索引继续分组，保留源 `]` 的可选参数边界。OMML 与 MTEF 的定界符生成器省略标点定界符后的自动空格，并为两端的命名定界符保留控制词分隔，例如 `\left(x\right)` 与 `\left\langle x\right\rangle y`。这些整理保持数学绑定与样式作用域；单原子基底去分组可能改变 TeX 字体的斜体修正及脚标像素位置，阅读表示不保证原件排版度量一致。

## 转换器输出约定

Word 和 PPTX 的 OMML 共用 [office-math-latex.ts](../../src/office-math-latex.ts) 解释数学字母。转换先确定去掉字体后的数学字符，保留希腊字母变体。粗斜体 𝝕 与 𝝅 分别输出 `\boldsymbol{\varpi}` 与 `\boldsymbol{\pi}`；粗斜体 𝝐 与 𝜺 也保留各自的 epsilon 字形。普通衬线斜体字母采用默认数学样式，例如 `𝑆` 输出 `S`，U+210E 输出 `h`。

字体可以同时来自字符本身和 OMML 的 `m:scr`、`m:sty` 运行属性。字符和运行交界处重合的字体命令只应用一次，例如具有双线字体的 ℝ 输出 `\mathbb{R}`。不同的字体与字重可组合，如粗花体 `\boldsymbol{\mathcal{F}}`。`m:nor` 的文本运行使用 `\text`。由数字、常用标点、运算符或省略号构成的普通直立运行使用默认数学字形，例如 `Z_0` 和 `\cdots`；直立字母仍带 `\mathrm`。

整道公式仅含一个单行公式数组、行内也没有显式对齐点或换行时，阅读表示直接输出该行。多行公式数组使用 `gathered`，矩阵使用 `matrix`。排版属性和可见数学表达分别保存在转换证据和阅读文本中。

OMML n-ary 运算符输出运算符命令及其下标/上标形式的上下限，例如 `\sum_{i=1}^n {x}`；`m:limLoc` 的对象取值记入 `provenance.layoutNotes`，输出文本不含 `\limits` 与 `\nolimits`，同一结构在行内与 `oMathPara` 中文本相同。

[word-mtef-render.ts](../../src/word-mtef-render.ts) 将 MTCode 间距字符 EF02、EF03、EF04、EF05、EF06、EF22 分别投影为 `\,`、`\:`、`\mspace{6mu}`、`\quad `、`\qquad `、`\!`。EF08 表示 1/72 英寸的显式间距。位于同一序列内容之间且后续不是附着式上下标的连续多个无修饰 EF08 合并为按记录数量计量的 `\hspace{Nbp}`，并记录字节区间及宽度。单个 EF08、序列边缘的 EF08 和紧邻附着式上下标之前的 EF08 计入已解析记录。连接可见片段时，TeX 控制词与后续字母之间保留词法边界，例如 `→`、EF08、`x` 投影为 `\to x`，箭头模板后接字母为 `\rightarrow{}b`。上下标模板绑定前一个可见基底，`x`、EF08、上标 `2` 投影为 `x^2`。只含 EF08 的公式按空源处理并显示 `\text{[MTEF empty equation]}`。

MTEF v3 中字体类型为 24、标志位为零的 EB02 字符记录投影为细间距 `\,`。`provenance.readability.sourceSpacing` 记录该字符的字节区间、字体类型和映射依据。[LibreOffice MTEF v3 解析器](https://github.com/LibreOffice/core/blob/22ff0b69813dc0358de5d6280ac3ef30cbd3a25b/starmath/source/mathtype.cxx#L481-L492)

## 函数源证据

[word-mtef-render.ts](../../src/word-mtef-render.ts) 的共享渲染器将 MTEF `fnFUNCTION=2` 的连续、无修饰字母数字记录视为候选函数名称；v5 的 `CHAR_FUNC_START` 是候选边界。仅当完整名称等于当前内建函数白名单时，才生成 `\sin`、`\cos`、`\tan`、`\exp` 等命令。函数类型的未知名称、`cosο` 和 `log10` 不按前缀或后缀拆成已知函数。v3 通过 [word-mtef-reader.ts](../../src/word-mtef-reader.ts) 进入同一渲染器。命中的函数记录名称、源字节起止位置及 `MTEF fnFUNCTION=2` 依据。

MTEF 普通直立/文本类型的拉丁字母保留 `\mathrm`，ASCII 数字与标点采用默认直立字形，显式文本采用 `\text`。非 ASCII 数学字形的源直立样式继续保留，例如 `\mathrm{\pi}`。字体外观、颜色、精确位置和原件数学等价性由原有证据字段记录其未验证范围。

Word 与 PPTX 的 OMML 转换器在 `m:func/m:fName` 中从文本运行读取函数名。已解释的字体、颜色与填充属性保留其外观证据，`exp` 等内建名称投影为函数命令。正文中独立书写的直立字母仍可输出 `\mathrm{exp}`。粗体、脚本字形及带未解析结构的函数名保留转换结果。参数槽只存一个普通左括号时，LaTeX 直接输出该括号，后续源内容可接续为 `\exp(il\theta)`。

Word 的线性源文本为函数参数添加括号。`m:func/m:e` 的可见内容恰好为字面 `(` 时沿用该括号，后续同级节点可携带余下的参数文字和闭括号。

[word-axmath.ts](../../src/word-axmath.ts) 的已解码直立字符提供样式证据，当前整理将 `\mathrm{c}\mathrm{o}\mathrm{s}` 合并为 `\mathrm{cos}`；私有格式的已观察语法中没有可供本实现使用的独立函数角色，故不推断为 `\cos`。

## 输出证据与边界

各静态转换器的 `provenance.readability` 包含版本、整理输入 SHA-256、实际规则次数和状态。MTEF 另含 `sourceFunctions` 和 `sourceSpacing`，其中间距的字节范围相对于 MTEF 负载起始位置。OMML 转换器版本为 `omml-latex-v8`，MTEF 为 `mtef-static-latex-v5`，AxMath 为 `axmath-static-latex-v2`。

Word 源图构建在访问已解析的 OMML 节点时调用 [office-math-omml.ts](../../src/office-math-omml.ts)。[word-omml.ts](../../src/word-omml.ts) 将转换结果、诊断与 [word-omml-text.ts](../../src/word-omml-text.ts) 生成的 `omml-recursive-text-v4` 线性源文本绑定到同一公式对象。通过验证的 Word 2010 run 文字填充保留在源 XML 和 `provenance.wordRunAppearance`，其中记录 XML 片段和公式内路径。合法的 Word 批注范围、批注引用、字符样式引用及上次分页标记保留在源 XML。位于公式末端的普通换行和批注引用分别投影为公式后的换行及批注锚点。线性表示显示数学结构与未解释内容。`mathProfile` 保存转换版本、诊断与排版说明。诊断记录相对于公式根的节点路径及源 XML 片段。LaTeX 转换失败时读取线性源文本。超过单公式源片段的 1,000,000 UTF-8 字节预算时，阅读表示标为 `blocked`。

PPTX 公式由 `pptx-compat.ts` 取转换结果的文本，以 `$…$` 写入当前幻灯片的段落，并以诊断是否为空区分完整与部分转换。PPTX parse 指纹纳入 OMML 转换器和共享 LaTeX 模块的内容摘要。源 XML、二进制摘要、未解释字节区间与可见局部解释标记由对应转换器保存。

公式整理保留数学结构。数学作用域内有四个或更多连续 `\ ` 且后方无脚标或撇号时，用 `\quad` 表示分隔，并记录整理次数。其他显式间距命令保持原样。转换结果受源转换器的有限语法、Unicode TeX 字体与数学包要求及未知内容的局部解释范围约束。

OMML 中通过结构和属性检查的 Word 书签与拼写、语法校对标记保留在源 XML 中。数学 LaTeX 和线性源文本跳过这些定位标记。

Word 图物化的测试覆盖原生 OMML 和嵌入 CFB 对象。[OMML 测试](../../test/word-omml.test.js) · [MTEF 与 AxMath 测试](../../test/word-embedded-math.test.js)。

## 字体绑定符号

字体编码表按声明的字体别名选择。表中的字节可以来自原始 8 位值、U+F000–U+F0FF 偏移，或该字体在 Unicode 归档中记录的历史私用码。例如 Symbol 的 U+F8EB 和 U+F0E6 都指向字节 E6，读作左圆括号上部 `⎛`。旧码到字节的对应关系与字节表一起校验摘要。Webdings 采用 WG2 N4384 第 7 节的字节索引，Zapf Dingbats 采用 Adobe 编码和十四个装饰括号的 Unicode 3.2 对应值。[符号表读取器](../../src/symbol-maps.ts) · [Webdings 来源](https://www.unicode.org/wg2/docs/n4384.pdf) · [Adobe 编码归档](https://www.unicode.org/Public/MAPPINGS/VENDORS/ADOBE/) · [Apple Dingbats 表](https://www.unicode.org/Public/MAPPINGS/VENDORS/APPLE/DINGBATS.TXT)

对于能关联到具体嵌入字面的字符，解码器从 Unicode 或 Windows Symbol cmap 定位字形，PDF 也可以直接提供源字形 ID。`post` 表中的名称经过 Adobe Glyph List 2.0、`uniXXXX`、`uXXXXX` 和组合名称规则解释，结果可以是多个字符。[字体解码器](../../src/font-pua.ts) · [Adobe 字形名称规范](https://github.com/adobe-type-tools/agl-specification)

OpenType 字体设置 `head.flags` 第 14 位时，字形只代表码位范围，这类占位轮廓不参与字符推断。[OpenType 字体头](https://learn.microsoft.com/en-us/typography/opentype/spec/head)

Word 和 PDF 将已绑定到来源的候选交给同一套排序规则。表中顺序从高到低。[候选选择](../../src/font-pua-policy.ts)

| 顺序 | 规则 | 取值依据 |
| --- | --- | --- |
| 1 | `reverse-cmap` | 嵌入字形唯一对应一个直接的 Unicode cmap 码点，正向映射也指回该字形 |
| 2 | `source-glyph-name` | PDF 操作数字节的编码声明给出字形名，通过该名取得字符 |
| 3 | `source-symbol-byte` | 实际 PDF 操作数或嵌入字形对应的 Windows Symbol 编码字节，在已确认字体的固定表中有映射 |
| 4 | `glyph-name` | 嵌入字形的 `post` 名称可解释为 Unicode 文本 |
| 5 | `reverse-cmap-alias` | Unicode cmap 中的非唯一对应，或多对一子表提供的别名 |
| 6 | `declared-font-map` | 以源私用码和声明字体查历史编码表 |

同级候选按其码表绑定依据排序。仍然并列时，优先选择 NFKC 规范化后保持原样的文本，再按 Unicode 标量顺序选择。输出保留选中的原始字符序列。得到相同文本的规则可以相互印证。产生多个不同文本时，正文采用排在首位的读法，`SYMBOL_PUA_CONFLICT` 提示读者查看诊断。`conflict.selected` 和 `alternatives` 保存规则、文本和可用的字形 ID、名称或字节，备选记录最多八项，超出的数量记在 `omittedAlternatives`。没有可准入读法时保留码点标记。

DOCX 的 OMML 合并文档默认运行属性、段落和字符样式链及 `m:r/w:rPr`，按字符选择字体槽。显式数学样式与嵌入字面冲突、源数学运行的直接加粗或斜体缺少对应数学样式证明、或 Word 样式链未解析时，符号保留原位码点标记。`m:nor` 普通文字采用已合并的 Word 运行格式。PowerPoint 的 OMML 投影由 `pptx-compat-math.ts` 保留作用域内的 Word 与 DrawingML 运行属性，并把可验证的 DrawingML 字体上下文交给共享转换器。转换证据保存于 `provenance.symbolMappings` 及幻灯片审计中的 `mathDiagnostics` 和符号映射。未知 PUA 在 LaTeX 中显示 `\text{[U+XXXX]}`。空 OMML 记录 `MATH_SOURCE_EMPTY`，在幻灯片的源位置显示 `[equation unavailable: source empty]`。可用的 AlternateContent 图片继续提供视觉来源。

Word 普通运行文字中，U+F020–U+F0FF 选中非符号字体且没有相应的嵌入声明时，可用其余槽中唯一符合条件的符号字体解码。转换证据记录原字体解析结果、替代字体槽和锁定字表；若有多个不同的候选符号字体则保留未映射状态。

Monotype Sorts 的稀疏字表依据 [SAS/GRAPH 字形表](https://support.sas.com/documentation/cdl/en/graphref/63022/PDF/default/graphref.pdf#page=193)，将 `0x34` 映射为 U+2714 `✔`，将 `0x38` 映射为 U+2718 `✘`。字表的名称匹配和摘要随其它锁定符号表一起记录。

PowerPoint 的内部 OLE 公式通过共享的 CFB 公式读链解释 Equation Native、MathType MTEF 和 AxMath Contents。源流、载荷摘要和诊断关联到原对象，保存的预览仍可读取。载荷部分解码时，阅读保留已解码内容以及局部未解码标记。无法解码的对象记录 `MATH_OBJECT_NOT_DECODED`，并在没有可用预览时显示 `[equation object not decoded]`。详见 [Worker 与解析](worker-and-parsing.md)。
