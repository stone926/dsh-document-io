# 图片与 Office 路径

## 路径与所有者

| 路径 | 主要源码 | 语义 |
|---|---|---|
| PDF 物理页 | [pdf-worker-client.ts](../../src/pdf-worker-client.ts)、[pdf-worker.ts](../../src/pdf-worker.ts) | Node PDFium 渲染原 PDF 与 Office 布局 PDF |
| 演示稿源幻灯片 | [office-slide-renderer.ts](../../src/office-slide-renderer.ts) | OfficeKit 直接绘制所选源幻灯片并返回 PNG |
| Office→PDF | [office-pdf-adapter.ts](../../src/office-pdf-adapter.ts) | 通过共享 Office 服务转换布局 PDF |
| 源幻灯片图 | [document-service.ts](../../src/document-service.ts) | 按源幻灯片顺序映射到 Office 布局 PDF 并渲染对应物理页 |
| 演示稿内嵌图 | [pptx-pictures.ts](../../src/pptx-pictures.ts)、[picture-resources.ts](../../src/picture-resources.ts) | 保存可直传的原始图片或按裁剪和转换证据生成 PNG |
| 共享 Office 服务 | [office-host.ts](../../src/office-host.ts) | 按能力查找 `ctx.officeKit` 并校验 provider 的 generation |
| DOC/XLS/PPT→OOXML | [office-normalizer.ts](../../src/office-normalizer.ts) | 归一化产物与来源链 |
| XLSX 重算 | [workbook-recalculator.ts](../../src/workbook-recalculator.ts) | 原公式和保存缓存与重算结果的共同证据 |
| 工作表区域图 | [office-range-renderer.ts](../../src/office-range-renderer.ts) | 经能力门控的单个保存网格图 |

宿主保存 attachment 的过程见 [工具合同](host-contracts.md)。

DOC 布局 PDF 与 DOCX 归一化先通过同一转换输入准备流程。采用字段可见性修正时，`normalization/report.json` 和 `layout/meta.json` 的 `docFieldVisibilityPreparation` 分别记录各自转换输入及副本摘要与修改记录数。准备流程修改私有副本，输入策略标识参与 DOC 资源绑定。[转换副本](worker-and-parsing.md#word-公式与二进制源证据)

## 文本与视觉互不冒充

已知页的 `view=image` 直接独立渲染，不等待全文文本。一次 read 只返回一个实际 image block，由调用模型使用自身多模态能力理解；export PNG 不需要模型有 image 输入能力。caption、OCR 文本、URI 都不代表像素已经送入模型。

PDF 原生文本的 `[page n]` 使用同一物理页顺序，包括封面与空提取页。文字页索引的惰性图像配方绑定来源摘要，首次渲染时核对实际页号和总页数与原生索引一致后冻结图像指纹。原文件路径的图像请求读取当前来源。PDFium 个别字体字形差异仍须结合图像诊断判断。

虚拟图片资源统一命名为 `image.png`。模型图片读取先校验当前路由声明的图片输入能力，再按附件服务的 MIME 名单和来源表示选择输出。无需裁剪的受支持内嵌图保留文件字节、实际 MIME、原有帧和元数据。宿主接收图像后会校验、归一化并记录附件；模型适配器按请求尺寸、字节预算取该附件的请求版本。工具结果使用宿主返回的 MIME 和尺寸。便携导出内嵌图的文件扩展名与写入的媒体格式一致。[附件提交](../../src/host/image-tool.ts) · [图像资源](../../src/document-resources.ts)

## PDF 物理页图

Node worker 用屏幕显示语义绘制有效 CropBox、旋转、可见普通注释及静态表单外观，输出白底 PNG。完整页以部署 DPI 为目标，必要时在分配位图前按边长和像素预算缩小，编码超出 PNG 字节预算时继续缩小重试。受支持的页内裁剪只分配该选区的目标位图。裁剪使用 PDF 点坐标，偏移页框和旋转页的任意区域请求返回页映射错误。

原 PDF、Word 布局 PDF、演示稿布局 PDF 和工作簿打印 PDF 的物理页图使用同一套渲染参数、页号与页总数校验、超时、取消及图片产物检查。渲染缓存包含来源与 PDF 摘要、页号、有效预算、渲染身份（含当前 PDFium 字体回退策略 `fontPolicy`），以及适用的 Office 转换身份。文本索引的图像叶、图像读取和 PNG 导出使用同一渲染入口。

PDFium 字体回退与诊断跨平台运行：[pdfium-engine-font.ts](../../src/pdfium-engine-font.ts) 使用 [font-charset.ts](../../src/font-charset.ts) 的 `decodePdfFontNameBytes` 解码 PDF 字体名（涵盖 UTF-8 与原始 GB18030/Big5/Shift-JIS/EUC-KR 字节）；[pdfium-system-font-files.ts](../../src/pdfium-system-font-files.ts) 通过共享 [font-catalog.ts](../../src/font-catalog.ts) 和 [font-sfnt.ts](../../src/font-sfnt.ts)（含 `extractTtcFace` 单面提取）在 Windows、macOS、Linux（Fontconfig 与直接目录扫描，含用户字体目录）和 WASM 上发现经 cmap 验证的 CJK（`zh-cn`、`zh-tw`、`ja`、`ko`）及 Unicode 数学/符号回退字体。[pdfium-engine-runtime.ts](../../src/pdfium-engine-runtime.ts) 通过 `EPDFFont_RegisterMemFont` 与 `EPDFFont_AddFallbackFont` 注册受 64 MiB 预算约束的独立 TTF/OTF 回退字体，Linux 原生路径同时经 [pdfium-linux-fonts.ts](../../src/pdfium-linux-fonts.ts) 附加额外与用户字体目录，WASM 路径经 [pdfium-wasm-fonts.ts](../../src/pdfium-wasm-fonts.ts) 在 `FPDF_SYSFONTINFO` 中按家族名/别名与字符集匹配字体。[pdfium-raster-bitmap.ts](../../src/pdfium-raster-bitmap.ts) 与 [pdfium-raster-font-warnings.ts](../../src/pdfium-raster-font-warnings.ts) 在逐页渲染前后检查 `EPDFDoc_CountMissingCharacters`，并遍历页面及表单文字对象，在全部平台上报告缺失语言包的非嵌入 CJK 字体以及非嵌入的非 Base-14 符号字体。

## 演示稿内嵌图片

演示稿图片通过源对象和包内关系定位。未裁剪的 PNG、JPEG、WebP、GIF 通过源格式、画框和预算检查后，按原字节及实际扩展名登记。读取动画原图保留编码帧。需要还原 DrawingML 选区时，渲染器应用 EXIF 朝向、srcRect 源选区与 stretch/fillRect 的目标边界，必要时补透明边距并限制输出尺寸。转换后的图片以 PNG 登记。每一处出现有独立的来源记录，内容相同的产物按摘要复用。

Office 子进程按清单中产物编号首次出现的顺序，将去重后的图片字节分批写入 `picture-assets.bin`。每幅图片以四字节小端长度为前缀，前缀使用按清单条目数限定的传输预算。宿主将文件中的图片与 `picture-resources.json` 中的产物编号逐项对应，校验格式、尺寸、摘要和预算。图片的 meta.json 记录源 part、关系、摘要及可用的裁剪证据。显式 PNG 导出从绑定的图片生成 PNG。幻灯片整页预览来自呈现布局的 PDF。

## Word 保存图像

[word-images.ts](../../src/word-images.ts) 记录图片和 OLE 保存预览的来源、尺寸与裁剪。模型查看无裁剪的受支持源图时，Word 读取路径核对源定位、长度与哈希，返回原始媒体和 MIME。显式 PNG、需要裁剪或源类型需要转换时，[word-preview.ts](../../src/word-preview.ts) 按计划生成预览。BMP 由 TypeScript 解码；WMF/EMF 在 Windows x64/ARM64 上由 GDI+ 绘制，在其他平台或显式选择 `metafile-svg` 时转为有界 SVG 并经 Sharp 栅格化。

位图保留解码后的原像素尺寸，调色板透明色与 alpha 转为 RGBA。解码前检查 `maxImagePixels` 像素量和 `maxImageDimension` 最大边长，重编码后按 `maxImageBytes` 检查 PNG 字节量（三项均由宿主 `Config` 提供，默认 32 MiB 字节、32 × 1024² 像素与 16384 像素边长；宿主 attachment 能力可再收紧）；超预算以 `IMAGE_BUDGET_EXCEEDED` 记录到对应对象。PDF 页渲染产物、内嵌图准备与 Word 静态图共用这些配置键。

带物理 frame 的 placeable WMF/EMF 从源标头读取边界和物理尺度。Placeable WMF 使用每英寸逻辑单位，EMF 使用以百分之一毫米记录的物理 frame。策略 `word-metafile-300dpi-min256-v1` 的目标为 300 dpi，极小预览的最小长边为 256 px。实际分配画布之前，目标受 `maxImageDimension` 和 `maxImagePixels` 限制。两类图元后端共享 [office-metafile-inspect.ts](../../src/office-metafile-inspect.ts) 对实际使用字体、字符集、符号字节和 `ETO_GLYPH_INDEX`/`DrawDriverString` 的静态盘点，并输出 `fontReport`（PPTX 内嵌图证据按需记录）。

Windows x64 和 ARM64 使用包管理器安装对应的可选 Koffi 预构建绑定（后端标识 `windows-gdiplus/.../fonts-v2`）。受监督的 Node Office 进程先经 [office-gdi-fonts.ts](../../src/office-gdi-fonts.ts) 核验 GDI 实际选中的字体与字形（`GetTextFaceW`、`GetGlyphIndicesW`），对磁盘可见但未在会话注册的系统/用户/Office 私有字体按需调用 `AddFontResourceExW(..., FR_PRIVATE)` 进行进程私有注册，为仅含 Symbol cmap 的字体修补 `lfCharSet`（`0→2`），在系统 ACP 与 CJK WMF 字体名编码不一致时替换为跨区域 ASCII 别名；当已锁定符号字体（如 `MT Extra`、`Symbol`、`Wingdings`）在主机完全缺失且未使用原始字形索引时，经 `SetWinMetaFileBits`（附显式 `METAFILEPICT` HIMETRIC 范围）转为 EMF 。缺失字体的全部文本记录都能保持原始字符间距、每个目标恰占一个 UTF-16 码元且替代字体的字形通过 GDI 核验时，按字体一起重写。涉及补充平面字符时保留源文本与字体记录，字体报告给出间距限制。随后调用 `gdiplus.dll` 和 `shlwapi.dll` 在透明位图上播放图元并生成 PNG，进程字体环境摘要参与缓存键。未裁剪且符合预算的输出直接复用原生 PNG。Office 进程仅在涉及像素转换或 `metafile-svg` 的分支加载 sharp 并禁用其操作缓存，PPTX 单次解析暂存至多 4 MiB 原生 PNG 以复用兼容分支校验及图片出现位置的栅格结果。

非 Windows 平台（或显式指定 `metafile-svg` 时）由 [office-metafile-svg.ts](../../src/office-metafile-svg.ts)（[office-metafile-wmf-svg.ts](../../src/office-metafile-wmf-svg.ts)、[office-metafile-emf-svg.ts](../../src/office-metafile-emf-svg.ts)、[office-metafile-svg-shared.ts](../../src/office-metafile-svg-shared.ts)）将 WMF/EMF/EMF+ 绘图与文本记录（含 `TA_UPDATECP`、`lpDx` 逐字符 `<tspan>` 定位、内嵌 DIB 以及经 `symbol-maps.ts` 解码的符号字体和 `font-catalog.ts` 解析的跨平台字体栈）翻译为有界 SVG 并由 Sharp 栅格化为透明 PNG。`doctor` 用同一 Office 进程运行 `generatedWindowsMetafile`（Windows x64/ARM64）和 `generatedMetafileSvg`（全平台）自检，验证合成 WMF 的颜色、透明边角和尺寸。[Microsoft GDI+ 说明](https://learn.microsoft.com/en-us/windows/win32/gdiplus/-gdiplus-loading-and-displaying-metafiles-use)

标准 WMF 没有物理 frame。`word-standard-wmf-window-1024-v2` 验证有界记录及单一正逻辑窗口，生成供原生解码器使用的 placeable wrapper。该路径按逻辑宽高比请求最长边 1024 px，渲染前应用相同像素/尺寸预算。绘图状态的保存必须发生在逻辑画框确定后。恢复记录的正或负索引须指向该画框内已保存的状态。窗口、viewport、map mode 和其他映射变更及非 comment escape 均拒绝。敏感操作按低字节识别，窗口、状态保存和恢复、escape、EOF 另要求规范函数号。EOF 后位于声明长度内外的全零 padding 合计至多 1 MiB，记录忽略字节数。源字节与摘要保持原件，provenance 使用 `wmf-window-logical-units` 和 `logicalBounds` 表示逻辑坐标。

`metafile-svg/v2` 对 WMF 保存和恢复完整绘图状态，根据相交的矩形剪裁计算有效区域。无压缩的 1bpp RGB DIB 图案画刷在尺寸至多 8×8 时转换为重复图案，`PATCOPY` 按当前画刷填充。超出支持范围的画刷和光栅运算计入未解释记录。

源证据包含 `sourceFormat`、`sourceMediaType`、`sourceBytes`、`sourceSha256`、`isVector`、`sourceWidth/Height`、`sourceDimensionsBasis` 和可取得的 `sourceDpi`。Placeable WMF 按源 frame 和 72 dpi 计算默认栅格尺寸，EMF 从源头部读取原始设备边界，两者使用 `sourceDimensionsBasis=metafile-native-raster`。标准 WMF 使用逻辑窗口尺寸，位图使用 `decoded-pixels`。带物理 frame 的 `rasterization` 记录策略、目标 dpi、最小长边、目标与实际像素尺寸、实际 `dpiX/Y`、源物理宽高以及 `budgetLimited`，标准 WMF 记录逻辑边界、请求和实际像素尺寸以及预算限制。

`dpiX/Y` 以媒体自身物理 frame 计算，Word 声明的显示尺寸是另一份源信息。保存预览的字体和图形受宿主字体环境、原件中内嵌位图质量及图元解码器的实际支持范围约束。图像表达继续标记 `correctness=not-independently-verified` 与 `visualMatch=not-verified`。缺少可用 WMF/EMF 处理器或媒体解码失败时，该对象记录 `STATIC_IMAGE_UNAVAILABLE`，详情保留可识别格式、源摘要与大小、identify/decode 阶段及有界原因代码。

## Office 约束

Office 视觉路径从授权的只读快照读取输入，保留 OLE、ActiveX、宏部件、外部关系及保存的域结果。容器格式识别、资源预算、源版本、取消、访问权限和产物一致性继续校验，实际转换失败以错误和恢复入口展示。

Office 使用宿主 `office-kit` 服务（`ctx.officeKit`）。布局转换调用 `convert`，DOC/XLS/PPT 归一化调用 `convertTo`，显式工作簿重算调用 `recalculate`，源幻灯片和工作表区域图调用 `renderImages`。provider 掌管引擎、队列和按调用会话归属的临时输出。插件校验归一化及重算结果并保存有界私有副本，保留原件摘要。布局 PDF、源幻灯片及工作表区域图告警附带 provider 返回的缺失字体名摘要，至多列出 12 项及余数。原 PDF 的文字提取与页图直接由 Node PDFium 处理。

归一化产物验证与 Office 包的流式入口共用 `zip-inflate.ts`。压缩和声明展开大小均不超过 64 KiB 的非空 deflate 成员可以在声明上限内一次展开；其余成员按块流式展开。该入口检查压缩数据的消费范围，调用方检查展开后的长度和 CRC。

通过原文件路径打开 Word 时，资源登记使用当前 Office 服务公开的 generation。宿主更换转换器或字体配置后，再打开原文件会建立对应版本的布局。直接打开已登记的资源 URI 时，仍能读取该登记中已经保存的页图。

CFB 尾部 padding 修复只在可证明不改变任何声明 stream 时应用于转换副本，记录原件/副本 SHA-256 和添加字节数。原件保留原始字节。输入策略 `source-content-1` 参与资源、归一化与区域图缓存身份。原生导入器、字体替换及保存对象的实际可解析程度决定渲染结果；转换成功不等于排版或语义无损。

PPT/PPTX 图像按源幻灯片顺序选择。插件在私有副本中恢复隐藏幻灯片的可见状态，并独立核对 OfficeKit 返回的幻灯片总数及所选页码。直接绘制结果按来源摘要、授权身份、幻灯片、图像预算及 provider 代次缓存。需要裁剪、DPI 超出直接绘制的 24–600 范围、provider 缺少直接绘制能力或直接输出超出预算时，插件通过布局 PDF 取图，并核对其实际页数与源幻灯片总数。Word 图像使用布局 PDF 的物理页。工作簿 `page` 选择打印 PDF 的物理页，遵循打印范围与分页设置，渲染的公式值可能不同于保存缓存。

工作表区域图使用共享 provider 渲染显式选择的保存网格。需要显示隐藏内容时，插件在私有 XLSX 副本中准备该工作表及选区内的行、列，保留原工作簿。区域可以覆盖源打印范围外的单元格。渲染证据记录原工作表可见状态、恢复显示的行记录和列跨度、默认隐藏状态、筛选器处理和源文件及渲染副本摘要。原工作簿的物理打印页遵循保存的可见状态和打印设置。

区域图默认启用，可由 `enableWorksheetRangeImages: false` 关闭。请求使用精确 `sheet` 和闭合 A1 `range`，与 `page` 互斥。插件查询当前 OfficeKit 的 `renderImages` 方法和 generation。OfficeKit 按需加载渲染引擎，插件校验返回的选区、PNG 和单图预算。引擎不可用时返回后端错误，取消的请求停止发布。证据记录 A1 单元格坐标、PNG 实际像素尺寸、有效请求 DPI 和图像摘要。缓存和渲染指纹绑定 provider 的 generation 及插件渲染器版本。[区域图渲染器](../../src/office-range-renderer.ts)

测试入口见 [pdfium-public-reading.test.js](../../test/pdfium-public-reading.test.js)、[picture-resources.test.js](../../test/picture-resources.test.js)、[office.test.js](../../test/office.test.js)、[office-range.test.js](../../test/office-range.test.js) 和 [real-office.test.js](../../test/real-office.test.js)。
