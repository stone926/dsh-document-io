# 数学公式阅读表示

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| LaTeX 可读性整理与共享 OMML 转换 | [office-math-latex.ts](../../src/office-math-latex.ts)、[office-math-omml.ts](../../src/office-math-omml.ts)、[office-math-omml-properties.ts](../../src/office-math-omml-properties.ts) | [office-math.test.js](../../test/office-math.test.js) |
| Word / PPTX 公式解码（OMML / EQ / MTEF / AxMath） | [word-omml.ts](../../src/word-omml.ts)、[word-omml-text.ts](../../src/word-omml-text.ts)、[word-eq.ts](../../src/word-eq.ts)、[word-mtef.ts](../../src/word-mtef.ts)、[word-mtef-reader.ts](../../src/word-mtef-reader.ts)、[word-mtef-render.ts](../../src/word-mtef-render.ts)、[word-axmath.ts](../../src/word-axmath.ts)、[pptx-ole-math.ts](../../src/pptx-ole-math.ts) | [word-omml.test.js](../../test/word-omml.test.js)、[word-embedded-math.test.js](../../test/word-embedded-math.test.js) |
| 字体绑定符号与 PUA 候选排序 | [symbol-maps.ts](../../src/symbol-maps.ts)、[font-pua.ts](../../src/font-pua.ts)、[font-glyph-names.ts](../../src/font-glyph-names.ts)、[font-pua-policy.ts](../../src/font-pua-policy.ts)、[font-pua-diagnostics.ts](../../src/font-pua-diagnostics.ts)、[unicode-text.ts](../../src/unicode-text.ts)、[assets/symbol-maps.json](../../src/assets/symbol-maps.json)、[assets/zapfdingbats-glyph-list.json](../../src/assets/zapfdingbats-glyph-list.json)、[assets/tex-math-glyph-list.json](../../src/assets/tex-math-glyph-list.json) | [pdf-native-service.test.js](../../test/pdf-native-service.test.js)、[font-pua.test.js](../../test/font-pua.test.js) |

## 公式转换管线与版本标识

| 源格式 | 转换入口 | 转换版本 | 降级与诊断 |
| --- | --- | --- | --- |
| Word / PPTX OMML | `office-math-omml.ts` + `word-omml.ts` | `omml-latex-v8` / `omml-recursive-text-v4` | 单公式深度 `128`、源 XML 字节 `1 MB`；未知节点输出 `\text{[OMML …]}` 并附节点路径诊断，失败时回退线性源文本 |
| DOCX / 原 DOC EQ 域 | `word-eq.ts` / `doc-eq.ts` | `word-eq-static-v2` | 仅在无保存结果时静态解释；保留源指令与诊断 |
| MathType / Equation Editor | `word-mtef-reader.ts` + `word-mtef-render.ts` | `mtef-static-latex-v5` | 区分 v3 / v5 记录头，映射 MTCode 间距与 `fnFUNCTION=2` 白名单函数名，未知记录保留字节偏移诊断 |
| AxMath | `word-axmath.ts` | `axmath-static-latex-v2` | 解码私有记录槽位，未解析字节保留诊断 |

- 所有公式转换器共享 `office-math-latex.ts`（`latex-readability-v4`）做安全的 TeX 词法整理：合并相邻同样式字母/数字分组、在安全边界去除无参数命令的空 `{}` 与单 ASCII 脚标花括号、解包命令引导单原子脚标基座（如 `{\lim}_{n\to\infty}`、`{\pi}^2`、`{\mathrm{H}}_3`）、保持数学函数后的组可递归整理、规范化定界符与数学字母字体（普通斜体输出基字符，粗斜体输出 `\boldsymbol{…}`，去重字符与运行叠加样式）。
- 整理器输入边界为 1,000,000 字符、100,000 token、128 层分组；遇不配对括号或未知宏时跳过整理并保留原串（`status=skipped`）。

## 字体绑定符号与 PUA 候选排序

Word、PPTX 与 PDF 共用 `symbol-maps.ts`（锁定编码表：Symbol、Wingdings、Webdings、Zapf Dingbats、Monotype Sorts 等）、`font-pua.ts`（嵌入字面 cmap 与 `post` 字形名解析）及 `font-pua-policy.ts` 的确定性排序规则（优先级由高到低）：

| 顺序 | 规则 | 依据 |
| --- | --- | --- |
| 1 | `reverse-cmap` | 嵌入字形唯一双向对应一个 Unicode cmap 码点 |
| 2 | `source-glyph-name` | PDF 操作数编码声明给出字形名 |
| 3 | `source-symbol-byte` | 实际 PDF 操作数或嵌入字形对应的 Windows Symbol 字节命中锁定字表 |
| 4 | `glyph-name` | 嵌入字形 `post` 表名经 Adobe Glyph List、Adobe Zapf Dingbats 字形名表（`a1`–`a206`）或 `uniXXXX` 解码 |
| 5 | `reverse-cmap-alias` | Unicode cmap 非唯一或多对一别名 |
| 6 | `declared-font-map` | 以源私用码和声明字体查历史编码表 |

- 同级并列按码表绑定依据、NFKC 保持原样优先、Unicode 标量序决胜；存在不同候选时取首位并报告 `SYMBOL_PUA_CONFLICT`（诊断最多保留 8 项备选及省略计数）；无可用读法时输出 `[U+XXXX]`。
