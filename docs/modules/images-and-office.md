# 图片与 Office 渲染路径

## 源码导航

| 路径 / 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 图像查询、多源批次与附件交付 | [host/query-image.ts](../../src/host/query-image.ts)、[host/image-tool.ts](../../src/host/image-tool.ts)、[host/image-overview.ts](../../src/host/image-overview.ts)、[image/overview.ts](../../src/image/overview.ts)、[presentation/image.ts](../../src/presentation/image.ts) | [read-image-query.test.js](../../test/read-image-query.test.js)、[image-overview.test.js](../../test/image-overview.test.js)、[attachment-image-reading.test.js](../../test/attachment-image-reading.test.js) |
| PDF 物理页渲染与跨平台 PDFium 字体回退 | [pdf-worker-client.ts](../../src/pdf/pdf-worker-client.ts)、[pdf-worker.ts](../../src/pdf-worker.ts)、[pdfium-raster*.ts](../../src/pdf/pdfium-raster.ts)、[pdfium-engine-runtime.ts](../../src/pdf/pdfium-engine-runtime.ts)、[pdfium-system-font-files.ts](../../src/pdf/pdfium-system-font-files.ts)、[pdfium-linux-fonts.ts](../../src/pdf/pdfium-linux-fonts.ts)、[pdfium-wasm-fonts.ts](../../src/pdf/pdfium-wasm-fonts.ts) | [pdfium-public-reading.test.js](../../test/pdfium-public-reading.test.js)、[pdfium-raster-boundaries.test.js](../../test/pdfium-raster-boundaries.test.js) |
| 原始栅格检查、Sharp 按需加载与附件编码 | [original-image.ts](../../src/image/original-image.ts)、[image-delivery.ts](../../src/image/image-delivery.ts)、[attachment-image-encoder.ts](../../src/image/attachment-image-encoder.ts)、[sharp-runtime.ts](../../src/image/sharp-runtime.ts)、[sharp-installation.ts](../../src/image/sharp-installation.ts) | [original-image.test.js](../../test/original-image.test.js)、[attachment-image-reading.test.js](../../test/attachment-image-reading.test.js) |
| DOC 源坐标示意图 | [word-source-diagram.ts](../../src/word/word-source-diagram.ts)、[doc-drawing-render.ts](../../src/doc/doc-drawing-render.ts)、[doc-drawing-geometry.ts](../../src/doc/doc-drawing-geometry.ts)、[doc-drawing-path.ts](../../src/doc/doc-drawing-path.ts) | [doc-drawing.test.js](../../test/doc-drawing.test.js)、[doc-drawing-reading.test.js](../../test/doc-drawing-reading.test.js)、[doc-native.test.js](../../test/doc-native.test.js) |
| 演示稿与 Word 静态图、BMP 与 WMF/EMF 图元渲染 | [pptx-pictures.ts](../../src/pptx/pptx-pictures.ts)、[picture-resources.ts](../../src/image/picture-resources.ts)、[word-images.ts](../../src/word/word-images.ts)、[word-preview.ts](../../src/word/word-preview.ts)、[office-static-image.ts](../../src/office/office-static-image.ts)、[office-bitmap.ts](../../src/office/office-bitmap.ts)、[office-gdiplus.ts](../../src/office/office-gdiplus.ts)、[office-gdi-fonts.ts](../../src/office/office-gdi-fonts.ts)、[office-metafile-svg.ts](../../src/office/office-metafile-svg.ts) | [picture-resources.test.js](../../test/picture-resources.test.js)、[pptx-pictures.test.js](../../test/pptx-pictures.test.js)、[word-images.test.js](../../test/word-images.test.js)、[word-preview.test.js](../../test/word-preview.test.js) |
| 共享 `ctx.officeKit` 适配（布局 PDF、格式转换、重算、幻灯片/工作表区域图） | [office-host.ts](../../src/office/office-host.ts)、[host-office-files.ts](../../src/office/host-office-files.ts)、[office-pdf-adapter.ts](../../src/office/office-pdf-adapter.ts)、[office-package-validation.ts](../../src/office/office-package-validation.ts)、[office-conversion.ts](../../src/office/office-conversion.ts)、[office-slide-renderer.ts](../../src/office/office-slide-renderer.ts)、[office-range-renderer.ts](../../src/office/office-range-renderer.ts)、[workbook-recalculator.ts](../../src/xlsx/workbook-recalculator.ts) | [office.test.js](../../test/office.test.js)、[office-range.test.js](../../test/office-range.test.js)、[document-selectors.test.js](../../test/document-selectors.test.js)、[real-office.test.js](../../test/real-office.test.js) |

## 图像查询与批次

- [image-tool.ts](../../src/host/image-tool.ts) 只注册 `query` 与可选 `dpi`（24–600）两个参数，`query` 必填，未声明字段被拒绝并指向查询写法。[query-image.ts](../../src/host/query-image.ts) 与 `read`、`export` 共用 `src/query/` 的编译、路径展开和任务冻结；`compileQuery({ tool: 'read_image' })` 在访问来源前拒绝 `recalc`、`visible`/`hidden`/`all`、`outline`、`lines`、`rg`。与 `read` 不同，任一来源表达式无匹配、任一任务失败或超限都会拒绝整个批次；所有任务验证通过并完成附件预算核算后才保存附件。
- 普通图片：查询恰好产生一个普通图片任务时，把该路径交给宿主原生图片工具并沿用其参数、授权与结果形态。出现多个普通图片，或普通图片与文档渲染图像混排时，以 `INVALID_ARGS` 拒绝；普通图片上的 `range` 也因仅支持工作簿而拒绝。普通图片任务按 1 页处理 `pages` 范围。
- 文档图像：每个 `(branch, source)` 任务绑定到权威来源版本并决定目标图像地址。根资源按整篇渲染规则取页、幻灯片或可见工作表区域；`pages` 选物理页、源幻灯片、Word 布局页或 Excel 打印页；`range` 取表、区域或 `range *` 的全部普通工作表；省略选择器时按各格式的整篇/整表规则。显式选中的隐藏幻灯片、隐藏工作表、筛选行或隐藏行列沿用同一渲染器的揭示与标注规则。
- `docio://` 地址按图像语义重新解析（`preferImage: true`）：页、幻灯片、工作表等单元的文字叶映射到同版本的兄弟 `image.png`，表内范围文字叶映射到对应区域图；表格、图表、绘图与图片叶按其图像路由交付。带 `hidden/`、`all/` 等文字内容层的 URI 以文字视图不能渲染为图像拒绝；版本清单 URI 不可渲染；`pages`/`range` 叠加在已绑定单元或终端叶上会在绑定后拒绝并给出在版本根上带选择器的查询建议。
- 顺序与合并：任务按查询分支顺序、来源展开顺序（路径词 → 花括号枚举/序列 → 字符类/通配匹配的码点序；同来源列表的排除词先过滤来源）以及右侧分组对逐页/逐区域输入展开的顺序排列；每个任务内部的多张图按单元或选区顺序展开，合并结果保持原顺序。`pages` 的有限区间在绑定来源后按各来源页数截断超出末页的部分，起点越界仍整批拒绝；批量上限在渲染前按截断后的声明页数检查，并在合并后复核图像数与逐图/累计字节、尺寸和像素；任一来源不匹配、渲染结果为空、页越界或超出 `imageLimits`、`maxImageBytes`、`maxImagePixels` 等预算都整批拒绝且不保存任何附件。
- 结果：单来源结果使用 `docio-image`，含 `root`、`source`、`images[]`、`notes[]` 与可选 `dpi`、`unitTotal`、`sourceChanged`/`versionHistoryHelp`。多来源时附 `sources`（去重后的全部来源，`source` 为第一个），不设 `unitTotal`；每个图像项保留各自版本化 `resourceUri` 与标签。原生调用逐图输出文本位置行与图像块（多来源每项带来源限定地址与格式）；多来源的 `<path>` 为来源摘要（同名不同版本时带 `(vN)`，超过四项追加 `(+N more)`）。
- 程序调用（PTC 子调用）的多图结果合并为一张有序总览：`images` 只含总览图，`panels` 按顺序保存各原图的 `resourceUri` 与 `caption`（多来源时含来源名），此时顶层不设 `dpi`；单图仍按普通图像交付。多来源总览的 `sources` 保留全部来源。
- 只把最终实际交付的图像记为已看：原生多图每张分别交付；总览只记总览图，`panels` 中的原图不因随总览出现而记为已读。自动看图提示与 `read`、`export` 共用会话内可见页图记录。

## 图像交付与预算规则

[图片说明](../../src/office/object-caption.ts) 在 Word、演示稿和工作表中提取可区分的标题、替代文字或名称，合并重复说明，识别默认编号名、文件路径、文件名与模板占位。阅读标记以 `alt`、`auto alt` 和 `name` 区分来源。短窗口优先保留资源地址。[搜索投影](../../src/view/search-projection.ts) 读取带引号的说明并映射到显示位置。图片所含的原始字符串随来源记录保存。

- `read_image` 与 PNG 导出共享 [页选择](../../src/view/pages.ts)。已闭合区间在请求入口展开。末尾的 `N-` 以起始页和前面已选的页码传递，在 PDFium 获取物理页数、Word 获取布局页数或 Office 获取源幻灯片数后确定末页。OfficeKit 直绘部分后缀时复用调用前检查过的输入，返回图像的页号、顺序与总数逐项核验。

- [索引色 PNG 裁切](../../src/image/png-top.ts)核对非交错静态图的容器、调色板、压缩流和过滤行。仅裁去底部的幻灯片图片可复用可见行的原始过滤字节，按源调色板和透明度生成 PNG。源过滤数据、输出文件与可见像素分别核对预算。
- 虚拟图像叶统一使用 `image.png` 路由；模型查看受 `renderDpi`（`read_image` 的 `dpi` 可按次指定 24–600）、单图上限（`maxImageBytes`、`maxImagePixels`）及宿主附件服务 `imageLimits`（消息图数、消息总字节、单图限制）共同约束，任一项超限即原子拒绝。
- 原生多图结果以总览头块与逐图 `[位置/尺寸/相对路径标签, 图像块]` 交替输出。模型程序的 `read_image` 绑定接收一个 `Image`；多图批次在同一轮选区解析、渲染、来源核验和预算检查后，由 [image-overview.ts](../../src/host/image-overview.ts) 送入附件编码工作线程。[overview.ts](../../src/image/overview.ts) 按渲染顺序从左到右逐行排列，标注页、幻灯片或工作表与选区，保持比例，按单图尺寸、像素和字节限制交付总览。`panels` 保存原图地址与标签。单图和 PNG 导出使用各自的原始图像路径。
- [墨迹合图](../../src/pptx/pptx-ink-image.ts)从图片载荷取出各笔的静态图，按页面绘制顺序合成透明图层。常规画笔按透明度覆盖，[荧光笔](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/mpc/pens-and-pen-options)按墨迹声明的 `maskPen` 颜色和覆盖范围对底色进行[按位与](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-wmf/781a06bd-af9b-48b7-8e7d-d922de0f9c26)。合图最长边为 3,000 像素，总量上限为 400 万像素，同时受单图预算约束。源图优先写入。合图和所有成员均可用时，[阅读投影](../../src/pptx/pptx-ink-projection.ts)显示一个带笔画数的图号，`read_image` 标记为 `ink composite`，图像元数据保存原图编号与顺序。其余情形保留各成员的阅读入口。
- [表格图片](../../src/pptx/pptx-table-images.ts)按 DrawingML 的 `srcRect` 和 [`fillRect`](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.fillrectangle?view=openxml-3.0.1) 计算源图可见范围。多个图格来自同一部件、各边与本格对应边界的偏差在四分之一格内且表格无报告的叠加层时，表格图像地址提供该内嵌原图。正文用 `[crop]` 保留各格位置。单格图像按部件与裁切参数复用图像地址，文字与图片同时保留。
- [公式表备用图](../../src/pptx/pptx-table-fallback.ts)核对 `AlternateContent` 两个分支的对象标识、框、列宽、跨度、普通单元格内容与公式所在位置。备用图的行高可以包含排版展开量。逐格裁切匹配或在多行公式位置重复引用同一张宽高比吻合的 PNG 时，未叠加其他图层的表格图像地址提供保存的预览，文字与公式来自选中的主分支。主图像先使用制品字节预算。图片清单按图像载荷顺序登记，宿主按 `pictureIndex` 恢复源对象顺序。
- [pptx-region.ts](../../src/pptx/pptx-region.ts) 为可唯一定位的 PPTX 原生表格和带表格标志、完整铺排的 PPT 形状组登记 `slides/N/tables/K/image.png`。`read_image` 使用表格短地址获取有来源标记的图像。幻灯片局部由声明框裁切。核验条件包括源部件、形状编号、可见性、轴对齐变换、视口内边框、直绘页序与页数、实际画布比例。按渲染像素向外取整，登记父图尺寸、SHA-256 和裁剪矩形。有圈注的表格使用幻灯片区域图。图像保留同一位置的重叠图层，渲染后的行可能超出声明的框，表格文字来自源单元格。
- [worksheet-range-input.ts](../../src/xlsx/worksheet-range-input.ts) 按工作簿来源格式和选区校验名称、序号、可见性与原件摘要。XLS 使用 [biff-visibility.ts](../../src/xlsx/biff-visibility.ts) 在原格式副本上修改选中表和相关行列的可见性位，保留 BIFF 记录偏移和缓存值。XLSX 使用 [worksheet-reveal.ts](../../src/xlsx/worksheet-reveal.ts) 按工作表关系处理隐藏行列和筛选。两者均记录渲染输入和实际渲染副本的摘要。
- 内嵌 PNG、JPEG、WebP 与 GIF 按原始容器和实际 MIME 识别。裁剪、方向调整与转码按需加载 Sharp。图像导出使用原始资产或指定格式的渲染结果。
- [PDF 位图提取](../../src/pdf/pdfium-figure.ts)按源像素尺寸解码，页面呈现使用裁剪和叠放后的画面。提取器按页对象、尺寸和编码字节唯一匹配图像流，[蒙版解码](../../src/pdf/pdf-native-raster-mask.ts)为同像素网格的 1 位或 8 位灰度软蒙版恢复直通透明度，受原图流和蒙版字节预算约束。具有 [Matte 声明](https://opensource.adobe.com/dc-acrobat-sdk-docs/standards/pdfstandards/pdf/PDF32000_2008.pdf#page=356)的 8 位 DeviceRGB 与 DeviceGray 图像按各分量的底色和透明度反解原色，输出到 PNG 的 RGB 通道。
- `read_image` 交付单帧内嵌图与保存预览时检查透明通道。附件编码线程根据边长至多 192 像素的采样图，按相邻像素的不透明度差统计透明边缘处的明暗笔画，透明度均匀时按可见像素加权，为透明区域选择白、灰或深色背景。明暗两类边缘的权重均超过总边缘的 5% 或 8 个不透明像素的等效值时使用灰底。`label.background` 与图片说明记录实际使用的底色。动画、存储资产和导出使用各自的源图或渲染路径。

## PDF 页图与图元渲染

- **PDF 物理页图**：原 PDF、Word 布局 PDF、演示稿布局 PDF 与工作簿打印 PDF 共用 PDFium 渲染管线（支持单页 `render_page` 与单文档句柄多页批量 `render_pages`，按屏幕语义绘制有效 CropBox、旋转、可见注释与静态表单）；单图超像素或字节预算时逐步缩小重试，多页渲染实时校验累计字节预算。通过 `font/font-catalog.ts` + `font/font-sfnt.ts` 跨平台发现经 cmap 校验的 CJK 与数学/符号回退字体，并在渲染前后核对缺失字体告警。
- [pdfium-figure.ts](../../src/pdf/pdfium-figure.ts) 复用页面几何遍历顺序，按页和序号读取 PDFium 位图，以源像素尺寸转码 PNG。独立图像受像素和编码字节限制。图片资源表示独立解码结果，整页渲染包含页面裁剪、遮罩与叠加对象。
- **WMF / EMF 静态预览**：`office/office-metafile.ts` 与 `office/office-static-image.ts` 校验标准/可放置 WMF（含前导 `META_SETMAPMODE(MM_ISOTROPIC/MM_ANISOTROPIC)` 及有界 `META_ESCAPE` 注释/PostScript 直通记录 `0x000F`/`0x0025`/`0x0026`）与 EMF（含递归校验嵌入 WMF 流的 `EMR_COMMENT_WINDOWS_METAFILE` 公有注释）；Windows x64/ARM64 上由 Office 子进程经可选 Koffi 绑定调用 GDI+（配合 `office/office-gdi-fonts.ts` 进程私有字体注册与缺失符号字体重写）；其他平台或显式选择 `metafile-svg` 时转为有界 SVG 经 Sharp 栅格化。BMP 由纯 TypeScript（`office/office-bitmap.ts`）解码。

DOC 和 PPT 的 [OfficeArt 图元文件](../../src/office/office-metafile-blip.ts) 保存源摘要与画框。画框为正、边界可表示且宽高比与显示尺寸一致时，解析器按 WMF 声明长度隔离记录，核对结束位置，登记尾部字节和最大记录长度差异。对连续的 EMF 注释分块 核对块数、长度、剩余量和校验字，记录 EMF 异或取反或整个 WMF 的字和为零。重组内容通过独立 EMF 校验后进入播放流程。普通记录可使用 OfficeArt 边界构造可放置 WMF。

[WMF 字符集检查](../../src/office/office-wmf-charset.ts)读取小图中逐字绘制的 `META_TEXTOUT`。系统字体记录使用简体中文字符集，文字使用 ANSI 字体，所有字符包与单个字形相符且字距支持逐字绘制时，渲染副本中的相关字体采用图内的简体中文字符集。GDI+ 和 SVG 共用该副本。原始字节、摘要和记录坐标仍取自源图。

[EMF 预览副本](../../src/office/office-metafile.ts) 核对文件长度和末尾记录。至多 16 MiB、尾部恰好 20 字节、调色板为空且 `SizeLast` 为零时，预览副本使用末尾记录的长度补全该字段，随后校验完整记录链。预览计划在 `previewRepair` 保存字段名、偏移和补全值，在原图记录中保存源文件散列。该类预览长边上限为 2048 像素，同时受图像预算限制。

[EMF 文字位置](../../src/office/office-emf-label-positions.ts)按保存与恢复的图形状态处理基线、显式参考点或移动后的当前位置以及矩形裁剪。[世界变换](../../src/office/office-metafile-transform.ts)同时用于 SVG 绘制与定位。旋转、镜像、字形索引或裁切范围无法核对的文字由预览图呈现。

[WMF 文字位置](../../src/office/office-wmf-label-positions.ts)在带画框的完整图中核对映射窗口、文字基线和字符包。标签按相同字号与基线合并。单独的[箭头图](../../src/office/office-wmf-arrows.ts)在水平线端点与三角箭头相接时显示方向，两条同跨度的反向线区分半箭头与整箭头。附带的闭合三角形按三个线段的端点、范围和中心定位。

标准 WMF 的逻辑画框由 `office/office-metafile-wmf-frame.ts` 从播放记录中确定。可验证注释之后、开始依赖窗口绘制之前，窗口原点和正尺寸可重新设定。对于跨阶段绘制，状态机核对成对的原点和范围、相等纵横比及设备上下文状态，将绘图阶段数写入 `rasterization.windowPhases`。SVG 播放器将各阶段坐标和逻辑笔宽映射到目标视口。

## 共享 `ctx.officeKit` 能力映射

| 能力 | 插件适配器 | 用途与核验 |
| --- | --- | --- |
| `convert` | `office/office-pdf-adapter.ts` | Office 转布局/打印 PDF（DOC 共用 `doc/doc-field-visibility-preparation.ts` 副本），按 `generation` 缓存 |
| `convertTo` | `office/office-package-validation.ts`、`office/office-conversion.ts` | `export` 整文档格式转换（`pdf`/`docx`/`odt`/`xlsx`/`ods`/`pptx`/`odp`），经 `validateOoxmlOutput` / `validateOpenDocument` / `%PDF-` 校验输出完整性 |
| `recalculate` | `xlsx/workbook-recalculator.ts`、`office/office-conversion.ts` | `recalculated/` 路由与 `export` 的 `recalc` 阶段对 XLS/XLSX 副本重算为 `xlsx`/`ods`（可串联转 `pdf`），按内容与代次缓存，保留原公式与缓存对照 |
| `renderImages` | `office/office-slide-renderer.ts`、`office/office-range-renderer.ts` | 单页或批量源幻灯片直接绘制（含隐藏页恢复与页数核验，受引擎协议上限 `10_000` 图 / `16_777_216` 像素与边长约束，不可用或超单图预算时回退布局 PDF）与工作表区域图（支持精确 `sheet`+`range`、仅 `sheet` 已用区域、省略选择器全可见表及自动分片，指定 `sheet` 时揭示隐藏工作表/行列与筛选器） |

GDI 图元按活动 LOGFONT 的字符集解码字节。129 使用 CP949，130 使用 Johab（CP1361）的音节、单个字母与 KS X 1001 符号和汉字映射。带 `ETO_GLYPH_INDEX` 的记录保留字形索引语义。SVG 回退渲染未知符号字体的字节时，以匹配字面的实际符号槽位绘制，缺少绑定的槽位显示为方块。[字符集分派](../../src/font/font-charset.ts) · [Johab 解码](../../src/font/font-johab.ts)
