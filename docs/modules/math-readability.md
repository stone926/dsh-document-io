# 数学公式阅读表示

Node 的 Word OMML 与 DOCX EQ 使用 [office-math-latex.ts](../../src/office-math-latex.ts) 进行 `latex-readability-v2` 整理。PPTX OMML、MTEF v3/v5、AxMath 和原始 DOC EQ 使用 [latex_readability.py](../../worker/dsh_document_worker/latex_readability.py)。两端提供源结构明确的脚标基底、根号索引、定界符生成和 LaTeX 片段整理。EQ 的准入与来源绑定见 [Word 源图](word-source-graph.md)。

Node 的字母分类和 Unicode 规范化使用运行时的 Unicode 数据。Word 读取指纹记录该数据版本。

## 字符串整理

解析器按控制词、转义字符、原始字符段及成对花括号分词。输入上限为 1,000,000 个字符、100,000 个 token、128 层分组。括号不配对、注释、词法控制命令或未列入当前命令集合的宏会使该次整理保留完整输入，并记录 `status=skipped` 及原因。

立即相邻、内容为普通字母或数字的 `\mathrm` 分组合并；立即相邻的简单 `\text` 分组合并，并保留字面空格及允许的单字符转义。嵌套文本作用域、混合样式、源间距命令和诊断标记构成合并边界。后接下标、上标或撇号的最终分组保持独立，因而 `\mathrm{a}\mathrm{b}_{x}` 整理为 `\mathrm{a}\mathrm{b}_x` 时仍对 `b` 绑定脚标。已识别数学参数内可递归整理；文本命令与带星号的运算符名称参数保持其词法边界，命令和参数之间的普通空白也计入作用域识别。

对明确不接受参数的符号/内建函数命令，在控制词边界已由后续 ASCII 标点、数字、空格、另一个命令或末尾确定时，删除用于分隔控制词的空 `{}`。已列入 `INFIX_SYMBOLS` 的中缀运算符与关系符号后接 ASCII 字母时，将 `{}` 换成由 TeX 控制词扫描器消耗的空格，例如 `z_1\pm{}z_2` 与 `\Leftrightarrow{}a` 分别成为 `z_1\pm z_2` 与 `\Leftrightarrow a`；命令与后续变量仍是独立 token。其他符号后接 ASCII 字母、以及所有符号后接非 ASCII 字符、脚标或撇号时保留 `{}`。例如 `\Delta{}=` 整理为 `\Delta=`，`\Delta{}E`、`\alpha{}ο` 保持原串，`\alpha{}_{x}` 整理为 `\alpha{}_x` 并保留空分组的绑定位置。

`\mathrm` 参数恰由一个已知无参数符号命令及其空终结分组组成时，参数的闭花括号已经提供控制词边界，因此 `\mathrm{\pi{}}` 整理为 `\mathrm{\pi}`。外层字体分组及其脚标基底保留，例如 `{\mathrm{\pi{}}}^{2}` 成为 `{\mathrm{\pi}}^2`；含内部脚标、撇号或其他内容的样式参数，以及 `\text` 内容，仍保留原词法结构。

数学上下标参数恰为单个 ASCII 字母或数字时，移除参数花括号；纯单子分组链一次展开。例如 `z_{1}`、`x^{2}`、`z_{{{1}}}` 分别整理为 `z_1`、`x^2`、`z_1`。紧随参数的普通字符为字母、数字、非 ASCII 字符或小数形式的“点号＋数字”时，最外层花括号保留，避免 `z_{1}2` 变成视觉上容易误读的 `z_12`。多字符、空参数、命令、样式、显式空格或间距、Unicode 和标点脚标保留分组；复合脚标内部可递归整理，例如 `x^{y_{1}}` 变成 `x^{y_1}`。`array`、`alignedat` 的配置参数采用独立语法，含这些环境的输入不应用脚标去括号规则。

源转换器在生成脚标结构时，仅对单个 ASCII 字母或数字基底省略外组，使 `{z}_{1}` 成为 `z_1`；复合基底、已有脚标、命令和空基底仍分组。根号次数为单个 ASCII 字母或数字时生成 `\sqrt[3]{x}` 一类形式；复合索引继续分组，保留源 `]` 的可选参数边界。OMML 与 MTEF 的定界符生成器省略标点定界符后的自动空格，并为两端的命名定界符保留控制词分隔，例如 `\left(x\right)` 与 `\left\langle x\right\rangle y`。整理器对输入中的间距命令原样保留。这些整理保持数学绑定与样式作用域；单原子基底去分组可能改变 TeX 字体的斜体修正及脚标像素位置，阅读表示不保证原件排版度量一致。

## 转换器输出约定

[office-math-latex.ts](../../src/office-math-latex.ts) 与 [omml_latex.py](../../worker/dsh_document_worker/omml_latex.py) 分别为 Word 与 PPTX 的 OMML 解释 Unicode 数学字母数字符号。普通衬线族的 MATHEMATICAL ITALIC 码位输出其 NFKD 基字符，不加字体命令：`𝑆` 为 `S`，希腊斜体为对应命令并带控制词终结分组，例如 `𝛼` 为 `\alpha{}`、`𝛼𝑥` 为 `\alpha{}x`。MATHEMATICAL BOLD ITALIC 输出 `\boldsymbol{x}`，U+210E（PLANCK CONSTANT，斜体 h）输出 `h`。其余字体族保留命令：粗体 `\mathbf`，双线 `\mathbb`，花体 `\mathcal`，哥特体 `\mathfrak`，等宽 `\mathtt`，无衬线（含其斜体）`\mathsf`，这些字体族的粗体形式外加 `\boldsymbol`。`m:sty`/`m:scr` 运行属性生成的 `\mathrm`、`\mathbf`、`\boldsymbol`、`\mathbb`、`\mathcal`、`\mathfrak`、`\mathsf`、`\mathtt` 与 `m:nor` 的 `\text` 按源属性输出。由此基底为 `𝑆`、下标为 `𝐴` 的 `m:sSub` 阅读文本为 `S_A`。

OMML n-ary 运算符输出运算符命令及其下标/上标形式的上下限，例如 `\sum_{i=1}^n {x}`；`m:limLoc` 的对象取值记入 `provenance.layoutNotes`，输出文本不含 `\limits` 与 `\nolimits`，同一结构在行内与 `oMathPara` 中文本相同。

[word_mtef.py](../../worker/dsh_document_worker/word_mtef.py) 的 MTCode 非标记间距字符按码位输出：EF02 为 `\,`，EF03 为 `\:`，EF04 为 `\mspace{6mu}`，EF05 为 `\quad `，EF06 为 `\qquad `，EF22 为 `\!`；EF08（一个 printer's point 的字距）不输出任何内容，其记录仍计入已解析记录。行内片段由 `join_pieces` 连接：空片段被跳过，前一片段以 TeX 控制词结尾且后一片段以字母或非 ASCII 字符开头时插入空分组 `{}`，因此 `→`、EF08、`x` 的序列为 `\to x`（经整理器把 `\to{}x` 的终结分组换成空格），箭头模板后接字母为 `\rightarrow{}b`。上下标模板以其前最近的非空片段为基底，`x`、EF08、上标 `2` 的序列为 `x^2`。只含 EF08 的公式没有数学内容，按空源处理并显示 `\text{[MTEF empty equation]}`。

## 函数源证据

[word_mtef.py](../../worker/dsh_document_worker/word_mtef.py) 的共享渲染器将 MTEF `fnFUNCTION=2` 的连续、无修饰字母数字记录视为候选函数名称；v5 的 `CHAR_FUNC_START` 是候选边界。仅当完整名称等于当前内建函数白名单时，才生成 `\sin`、`\cos`、`\tan`、`\exp` 等命令。函数类型的未知名称、`cosο` 和 `log10` 不按前缀或后缀拆成已知函数。v3 通过 [word_mtef_v3.py](../../worker/dsh_document_worker/word_mtef_v3.py) 进入同一渲染器。命中的函数记录名称、源字节起止位置及 `MTEF fnFUNCTION=2` 依据。

MTEF 普通直立/文本类型的拉丁字母保留 `\mathrm`，ASCII 数字与标点采用默认直立字形，显式文本采用 `\text`。非 ASCII 数学字形的源直立样式继续保留，例如 `\mathrm{\pi}`。字体外观、颜色、精确位置和原件数学等价性由原有证据字段记录其未验证范围。

Word 与 PPTX 的 OMML 转换器在 OMML `m:func/m:fName` 结构内识别函数名。该结构中的分散直立片段 `\mathrm{c}\mathrm{o}\mathrm{s}` 可整理为 `\cos`；正文数学序列中的相同片段合并为 `\mathrm{cos}`。粗体、脚本字形及带未解析结构的函数名保留转换结果。

Word 的线性源文本为函数参数添加括号。`m:func/m:e` 的可见内容恰好为字面 `(` 时沿用该括号，后续同级节点可携带余下的参数文字和闭括号。

[word_axmath.py](../../worker/dsh_document_worker/word_axmath.py) 的已解码直立字符提供样式证据，当前整理将 `\mathrm{c}\mathrm{o}\mathrm{s}` 合并为 `\mathrm{cos}`；私有格式的已观察语法中没有可供本实现使用的独立函数角色，故不推断为 `\cos`。

## 输出证据与边界

各静态转换器的 `provenance.readability` 包含版本、整理输入 SHA-256、实际规则次数和状态。MTEF 另含 `sourceFunctions`。OMML 转换器版本为 `omml-latex-v4`，MTEF 为 `mtef-static-latex-v4`，AxMath 为 `axmath-static-latex-v2`。

Word 源图构建在访问已解析的 OMML 节点时调用 [office-math-omml.ts](../../src/office-math-omml.ts)。[word-omml.ts](../../src/word-omml.ts) 将转换结果、诊断与 [word-omml-text.ts](../../src/word-omml-text.ts) 生成的 `omml-recursive-text-v2` 线性源文本绑定到同一公式对象。通过验证的 Word 2010 run 文字填充保留在源 XML 和 `provenance.wordRunAppearance`，其中记录 XML 片段和公式内路径。线性表示显示数学结构与未解释内容。`mathProfile` 保存转换版本、诊断与排版说明。诊断记录相对于公式根的节点路径及源 XML 片段。LaTeX 转换失败时读取线性源文本。超过单公式源片段的 1,000,000 UTF-8 字节预算时，阅读表示标为 `blocked`。

PPTX 公式由 `pptx_compat.py` 取转换结果的文本，以 `$…$` 写入私有副本的段落，并以诊断是否为空区分完整与部分转换。PPTX parse 指纹由 `SERIALIZER_VERSION` 标识这些转换规则。源 XML、二进制摘要、未解释字节区间与可见局部解释标记由对应转换器保存。

整理只改变已界定的 LaTeX 表达冗余。代数等价化、变量乘积转为函数、间距删除、箭头方向/位置改写和缺失内容补全均没有整理规则；斜体字母数字符号、n-ary 上下限位置与 EF08 字距的处理位于上述转换器生成阶段，整理器不对完成的字符串做对应改写。结果继续受源转换器的有限语法、Unicode TeX 字体与数学包要求以及未知内容的局部解释范围约束。

Word 图物化的测试入口为 [word-omml.test.js](../../test/word-omml.test.js)。Python 转换测试见 [test_latex_readability.py](../../worker/tests/test_latex_readability.py)、[test_omml_latex.py](../../worker/tests/test_omml_latex.py)、[test_word_mtef.py](../../worker/tests/test_word_mtef.py)、[test_word_mtef_v3.py](../../worker/tests/test_word_mtef_v3.py) 和 [test_word_axmath.py](../../worker/tests/test_word_axmath.py)。

## 字体绑定符号

Node 的 [symbol-maps.ts](../../src/symbol-maps.ts) 与 Python 的 [symbol_maps.py](../../worker/dsh_document_worker/symbol_maps.py) 从同一份 `symbol_maps.json` 读取固定字体编码表及精确字体别名。Symbol 映射结合 ReportLab 4.4.10 SymbolEncoding/AGL 与 Unicode U+239B–U+23AE 具名技术部件；部件记录 `component=true` 和源 glyphName，不将多个源部件拼为完整括号。只有 F000–F0FF 私用字符按字节偏移还原；其他 PUA 不取低字节。未映射字符显示 `[U+XXXX]`，诊断码为 `SYMBOL_PUA_UNMAPPED`；已映射记录使用 `SYMBOL_PUA_DECODED`。

OMML 通过源 `m:r/w:rPr/w:rFonts` 的逐字符字体槽声明解释 run 字符，转换证据保存在 `provenance.symbolMappings`。未知 PUA 在 LaTeX 中显示 `\text{[U+XXXX]}`，空 OMML 源以 `MATH_SOURCE_EMPTY` 和 `source-has-no-equation-content` 区分。PPTX 私有副本在无内容的空数学节点位置生成 `[equation unavailable: source empty]`，并保留带 part/math ID 的诊断；可用的 AlternateContent 图片 fallback 保留为图片对象；没有文字的 OLE 公式对象（ProgID 以 `Equation.` 开头）在预览图片可用时成为图片对象，否则在 AlternateContent 展开后留在幻灯片中的对象于其 frame 位置显示 `[equation object not decoded]` 并记录 `MATH_OBJECT_NOT_DECODED`，见 [Worker 与解析](worker-and-parsing.md)；缺失源 glyph、未知字体和未声明字体继承没有可用字形证据时仍保持局部未解释范围。
