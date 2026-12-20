# 数学公式阅读表示

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| LaTeX 可读性整理与共享 OMML 转换 | [office-math-latex.ts](../../src/office/office-math-latex.ts)、[office-math-latex-tokens.ts](../../src/office/office-math-latex-tokens.ts)、[office-math-latex-normalize.ts](../../src/office/office-math-latex-normalize.ts)、[office-math-omml.ts](../../src/office/office-math-omml.ts)、[office-math-omml-properties.ts](../../src/office/office-math-omml-properties.ts) | [office-math.test.js](../../test/office-math.test.js) |
| 电子书 MathML 主分支、上下标、矩阵、定界与修饰 | [ebook-mathml.ts](../../src/ebook/ebook-mathml.ts)、[office-math-marks.ts](../../src/office/office-math-marks.ts)、[office-math-gaps.ts](../../src/office/office-math-gaps.ts) | [ebook-mathml.test.js](../../test/ebook-mathml.test.js) |
| Word / PPTX 公式解码（OMML / EQ / MTEF / AxMath） | [word-omml.ts](../../src/word/word-omml.ts)、[word-omml-text.ts](../../src/word/word-omml-text.ts)、[word-eq.ts](../../src/word/word-eq.ts)、[word-mtef.ts](../../src/word/word-mtef.ts)、[word-mtef-reader.ts](../../src/word/word-mtef-reader.ts)、[word-mtef-render.ts](../../src/word/word-mtef-render.ts)、[word-axmath.ts](../../src/word/word-axmath.ts)、[pptx-ole-math.ts](../../src/pptx/pptx-ole-math.ts) | [word-omml.test.js](../../test/word-omml.test.js)、[word-embedded-math.test.js](../../test/word-embedded-math.test.js) |
| 图中公式、上下标与分数线 | [office-emf-reading.ts](../../src/office/office-emf-reading.ts)、[office-emf-math.ts](../../src/office/office-emf-math.ts)、[office-emf-fractions.ts](../../src/office/office-emf-fractions.ts) | [office-emf-reading.test.js](../../test/office-emf-reading.test.js) |
| 字体绑定符号与字符恢复 | [symbol-maps.ts](../../src/font/symbol-maps.ts)、[font-pua.ts](../../src/font/font-pua.ts)、[font-cmap.ts](../../src/font/font-cmap.ts)、[font-glyph-names.ts](../../src/font/font-glyph-names.ts)、[font-pua-policy.ts](../../src/font/font-pua-policy.ts)、[recovery-policy.ts](../../src/recovery-policy.ts)、[assets/symbol-maps.json](../../src/assets/symbol-maps.json) | [pdf-native-service.test.js](../../test/pdf-native-service.test.js)、[font-pua.test.js](../../test/font-pua.test.js) |

## 以基线定位的图内算式

演示稿中的 EMF 文字按绘制顺序保留字距、基线和字号。紧邻字母或数字的小字号偏移文字组成上下标。分数线从实线笔绘制的水平线段中提取，线段两侧的操作数分别共用基线，并以线段为中心。短线优先归并，内层分式整体参与外层分子或分母的定位。根号的末段与覆盖分式的上横线相接。行内位置由周围唯一相邻的正文基线确定。通过笔画定位的算式随附图像地址，来源中保存文字与线段记录的偏移。

## 公式转换管线与版本标识

| 源格式 | 转换入口 | 转换版本 | 降级与诊断 |
| --- | --- | --- | --- |
| Word / PPTX OMML | `office/office-math-omml.ts` + `word/word-omml.ts` | `omml-latex` / `omml-recursive-text` | 单公式深度 `128`、源 XML 字节 `1 MB`；未知节点输出 `\text{[unreadable part]}` 并附节点路径诊断，失败时回退线性源文本 |
| DOCX / 原 DOC EQ 域 | `word/word-eq.ts` / `doc/doc-eq.ts` | `word-eq-static-latex` | 仅在无保存结果时静态解释；保留源指令与诊断 |
| MathType / Equation Editor | `word/word-mtef-reader.ts` + `word/word-mtef-render.ts` | `mtef-static-latex` | 区分 v3 / v5 记录头，按连续的两行左大括号和空运算符上下限槽组合分段表达式，映射 MTCode 间距与 `fnFUNCTION=2` 白名单函数名，未知记录保留字节偏移诊断 |
| AxMath | `word/word-axmath.ts` | `axmath-static-latex` | 解码私有记录槽位，未解析字节保留诊断 |

- 所有公式转换器共享 `office/office-math-latex.ts`（配合 `office/office-math-latex-tokens.ts` 与 `office/office-math-latex-normalize.ts`）做数学字符投影与五阶段 Token 词法整理：
  - `latexText` 将数学上下文中的 Unicode 减号与全角运算符（`−`/`＋`/`－`/`＝`/`＜`/`＞`）归一为 ASCII 运算符，并在直体模式下仅对拉丁与希腊字母施加 `\mathrm{…}`，保留运算符、数字、标点、散文 `\text{…}` 与诊断标记在直体范围之外；普通斜体输出基字符，粗斜体输出 `\boldsymbol{…}`，去重字符与运行叠加样式。
  - 整理管线按顺序执行五阶段转换：（1）合并相邻同样式字面组（跳过含 `[unreadable part]`/`[missing denominator]`/`[U+XXXX]`/`[symbol]` 等诊断占位的 `\text` 组）；（2）解析显式 `U+2061` 函数应用为标准函数命令或 `\operatorname{…}`，并在脚本边界安全时将纯数字/非连续小数点 `\text{…}` 展平为普通数学数字；（3）将 4 个以上连续 `\ ` 折叠为 `\quad`，并将连续同单位 `\mspace{…mu}` 按精确宽度合并（`18mu` 折算为 `\quad`，`36mu` 折算为 `\qquad`）；（4）基于组内配对栈将对称定界符包裹的单 `matrix` 转为 `pmatrix`/`bmatrix`/`Bmatrix`/`vmatrix`/`Vmatrix`（仅在未直接附着脚标时），并对不含高结构、重音、单侧 `.`、`\middle` 且通过竖线边界守卫的简单定界符去除 `\left`/`\right`；（5）在安全边界去除无参数符号命令的空 `{}` 与单 ASCII 脚标花括号，并解包命令引导的单原子脚标基座（如 `{\lim}_{n\to\infty}`、`{\pi}^2`、`{\mathrm{H}}_3`）。
- 整理器输入边界为 1,000,000 标量、100,000 token、128 层分组；遇不配对括号或未知宏时跳过整理并保留原串（`status=skipped`）。

[word-mtef-reader.ts](../../src/word/word-mtef-reader.ts) 读取 MTEF v3 每条修饰记录的零终止字节。修饰符按记录顺序作用于字符，单钩箭头 14、15 分别用右、左上置鱼叉箭头表示。[word-mtef-v3.ts](../../src/word/word-mtef-v3.ts) 按已声明的文本字体读取 Times New Roman、Bookman Old Style、MingLiU、SimSun 及其 CP936 宋体名称对应的可打印 ASCII。符号字体的宽字符与对应字符表核对。[符号表](../../src/assets/symbol-maps.json) 依据 [MathType 字体编码](https://docs.wiris.com/using-mathtype-7/main-tutorials) 将 Euclid Symbol 和 Euclid Extra 分别关联到 Symbol 和 MT Extra。Marlett 的 0x62 和 0x72 字位按该字体的符号映射及字形轮廓表示为 ✓ 和 ✕。MT Extra 的并集和交集沿用对应运算符编码。模板 21–26 中的普通积分按保存的积分号数量和限位槽复原为单、双或三重积分。大型运算符模板 29–38 按选择器、限位槽与保存字形核对求和、乘积、余积、并集和交集，主体与限位可含多行堆叠。Equation Editor v3 产品标识为 1、单个顶层行或堆叠完整结束、数学内容非空且解析与渲染均无诊断时，四字节对齐载荷末尾的 1–3 个非全零字节记录为 `ignoredDwordSlackRange`，包含范围、摘要与预览。全零尾部记录为 `ignoredZeroTailRange`。v3 产品 1 的八字节记录仅含 FULL、END 和一个对齐字节时，数学内容标为 `empty-source`，对齐字节的范围单独保留。

[数学字重](../../src/office/formula-weight.ts)识别变量字重一致的完整子式，将重复的字重声明合入外层，保留直体、复合脚标基座和函数名。带普通变量、其他字母表或不明确参数的式子保留分段样式。OMML 的 `fName` 中明确标出的常用函数使用标准命令并保留上下标。样式和分组测试见 [formula-layout.test.js](../../test/formula-layout.test.js)。

[分支公式](../../src/office/formula-cases.ts)核对跨行单元格的左大括号、式子行数、逐行条件与可选序号。对应的阅读和导出按每个条件列出结果，窄窗口将条件放在结果下一行。表格证据与分隔值导出保留原行列布局。[优化式](../../src/office/formula-optimization.ts)按二列矩阵中的极值运算、变量域和约束标识表达目标与条件。

[公式正文](../../src/office/formula-reading.ts) 复用 LaTeX 词法分析，在可分离的顶层 `\text` 叙述和数学片段之间切换。命令参数、上下标、环境、未平衡的定界符及带缺口的公式保留在数学上下文。首尾与标点周围的排版空距按读序处理，成组空距可简写为 `\quad`。[断行](../../src/office/formula-wrapping.ts) 先保护可同行的短公式，再按命令、参数和脚本边界切分长式。源表达式与位置保留在解码结果和对象证据中。

[公式缺口](../../src/office/office-math-gaps.ts) 在解码节点处区分缺失的分子、分母、上下标等槽位，未识别的运算符、字符、结构与不可读片段。连续缺口保留各自位置，已核实的空尾记录按正文边界处理。Word 正文的行内标记和保存预览分别提供缺口位置和图像证据。`issues.txt` 按缺口类型合并公式，字节、模板编号、节点属性与原始消息保存在对象诊断中。

[PDF 公式行](../../src/pdf/pdf-native-math-rows.ts)按字形中心、数学基线、横线与上下墨迹范围定位分子和分母。单个原生行可按字形范围拆分，内层分数先与所在的操作数组合。读值用 `\frac{分子}{分母}` 表达，紧贴基线下方的小型整数比用 `_{分子/分母}` 表达。[分数布局](../../src/pdf/pdf-native-fraction-layout.ts)记录分界、分数线和嵌套关系，校验时核对上下范围与文字覆盖。高大括号右侧对齐的分段表达式按行列分隔表达式与条件。

[OMML 转换](../../src/office/office-math-omml.ts) 按 `groupChr` 的符号与上下位置处理跨字符的左右箭头、双向箭头和大括号。[组合箭头](https://www.unicode.org/charts/PDF/U20D0.pdf) 作用于整个参数，例如 `\overrightarrow{BA}`。图片替代文字中的单字符旧式 `\rm` 标注仅在整段符合简单符号和上下标语法时转为可读符号。

## 字体绑定符号与字符恢复

- `font/symbol-maps.ts` 对显式符号码及受支持的传统符号槽位查询锁定字表（Symbol、Wingdings、Webdings、Zapf Dingbats、Monotype Sorts 等）。内嵌字面的 Unicode `cmap` 使用准确码点，Windows 符号 `cmap` 使用适用的槽位约定。实际符号 `cmap` 确认历史字表中的槽位时，通用自定义 `post` 名称按槽位标签处理。内嵌字面的可靠映射与历史字表矛盾时，字表证据记录 `contradicted`。
- `font/font-pua.ts` 按源私用码与实际 SFNT 字面中的 GID 建立名义映射。唯一性的检查包含普通 Unicode 子表、多对一映射、format 14 的默认与非默认变体序列以及候选覆盖范围。已绑定的 `uniXXXX`、`uXXXXX` 和标准 `post` 索引名称提供约定证据。通用自定义 `post` 名称提供启发式证据，Zapf Dingbats 专用名称在对应命名域内解析。
- `font/font-pua-policy.ts` 在 `strict` 模式接受适用且无实质竞争解释的规范解码、约定映射或名义字形等价。`heuristic` 模式继承这些结果，并在未决位置按证据域合并支持。同源线索在一个候选上取最高支持，分差不足或候选展示覆盖不全时保留未决。已选择的字符直接进入阅读文本，未决字符显示为 `[unknown symbol]`。原始码位和候选映射保存在来源记录中，阅读提示列出可区分的候选文字。
- 字体恢复证据分别记录来源层、推导方式、证据状态、投影决策、恢复模式及规则版本。候选排序和最多 8 项的冲突列表用于复现与展示。

未决的歧义候选按规则顺序去重，`candidates` 保存至多八项，`omittedCandidates` 记录其余数量。PDF 行映射和电子书字符记录保留这些证据。

原生 DOC 的 EQ 读取保留 `\s` 两个元素的上下顺序。分数参数中，紧跟数字的因子括号按配对深度读取，括号内含未转义分隔符时保留歧义诊断。MTEF v3 根据成对的括号字形识别取整与混合区间，核对水平花括号的方向和注释槽。斜分数的两项用 `\frac` 表示。模板 42、43 使用独立符号槽和上下限，空运算符的空行槽仅在内容之间表示间隔。v3 无标志的 字体类别 24按 EB01、EB02、EB04、EB05、EB08 保留间距依据。v5 在相同条件下识别 EB04，字体类别 11 的 MTCode E98F 在未提供额外字位或字位为 0x67 时按中点运算符 `\centerdot` 输出。

[office-metafile-equation.ts](../../src/office/office-metafile-equation.ts) 按文字基线、字位、字号和画笔端点恢复图元预览。原生 PPT 中，单坐标系的公式预览可表示分数、单字上划线、帽号、两行左花括号、上下标和带限位的求和、并集、积分。[组合结构](../../src/office/office-metafile-groups.ts) 通过分数线划分上下两部分，用两列相互匹配的 Symbol 括号部件识别双行组合数，用选中的实心画笔、三段相连的折线和顶线识别根号。分子和分母中还可各含单层分式。布局识别核对每条线段和每个字符的归属。存在多种归属、未解释的笔画、字形索引、裁剪或绘制中途变换时保留原图入口。预览与源公式的解码状态分别记录。测试见 [office-metafile-equation.test.js](../../test/office-metafile-equation.test.js)。

[分段定义](../../src/office/formula-cases.ts) 识别等号后同一左大括号包围的多行式。每行都有可分离的表达式、逗号、显式间隔和关系条件时，正文以 `cases` 对齐两列。来自表格的分段式按跨行公式和各行的条件、编号配对。演示稿的[上下标](../../src/office/office-scripts.ts)保留在正文和 HTML 导出中，源文字自带的标签按字面转义。

[WMF 公式记录](../../src/office/office-wmf-reading.ts) 同时读取标准文件和带定位头的文件，先核对头部、边界和注释长度。单个完整 MTEF 的偏移相对源文件起点。只有 MathType 标识的文字图可由基线和横线重建短标签或分式。[单字符图](../../src/office/office-wmf-glyph.ts) 要求字形绘制记录、活动字体的字符集与 MathML 单个文字标记一致，在行内使用原字符。MTEF v5 的 `fnSPACE` 字体槽中，独立的 `EF01` 记入间距证据。

[word-mtef-preview.ts](../../src/word/word-mtef-preview.ts) 核对单个未决的 v3 字形与同一域结果关联的 WMF 文本。匹配条件包括完整的数学流、同名符号字体、字位、单字符绘制记录、全式文本顺序和上下标。证据记录原字位、WMF 摘要、记录偏移、显示字节和源诊断。原数学流和对应 WMF 均为空时，正文标记空对象，原始字段保留在 `binary/fields/N`。

MTEF v5 首条扩展记录为 102 且包含完整的 `TeX Input Language` 与输入字符串时，`editingInput` 保存该输入和字节范围。可见公式由后续 MTEF 节点生成。其他扩展记录保留字节范围和解码诊断。EQ 的居中叠印在两个参数分别是圆圈和 1 至 20 的数字、且字符处于基线时输出带圈数字。
