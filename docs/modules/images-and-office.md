# 图片与 Office 路径

## 路径与所有者

| 路径 | 主要源码 | 语义 |
|---|---|---|
| PDF 物理页 | [pdf-worker-client.ts](../../src/pdf-worker-client.ts)、[pdf-worker.ts](../../src/pdf-worker.ts) | Node PDFium 渲染原 PDF、Word 布局 PDF、演示稿布局 PDF 和工作簿打印 PDF |
| Office→PDF | [office-pdf-adapter.ts](../../src/office-pdf-adapter.ts) | 通过共享 Office 服务转换布局 PDF |
| 源幻灯片图 | [document-service.ts](../../src/document-service.ts) | 按源幻灯片顺序映射到 Office 布局 PDF 并渲染对应物理页 |
| 演示稿内嵌图 | [pptx-pictures.ts](../../src/pptx-pictures.ts)、[picture-resources.ts](../../src/picture-resources.ts) | 按保存图像和裁剪证据生成 PNG |
| 共享 Office 服务 | [office-host.ts](../../src/office-host.ts) | 按能力查找 `ctx.officeKit` 并校验 provider 的 generation |
| DOC/XLS/PPT→OOXML | [office-normalizer.ts](../../src/office-normalizer.ts) | 归一化产物与来源链 |
| XLSX 重算 | [workbook-recalculator.ts](../../src/workbook-recalculator.ts) | 原公式和保存缓存与重算结果的共同证据 |
| 工作表区域图 | [office-range-renderer.ts](../../src/office-range-renderer.ts) | 经能力门控的单个保存网格图 |

宿主保存 attachment 的过程见 [工具合同](host-contracts.md)。

## 文本与视觉互不冒充

已知页的 `view=image` 直接独立渲染，不等待全文文本。一次 read 只返回一个实际 image block，由调用模型使用自身多模态能力理解；export PNG 不需要模型有 image 输入能力。caption、OCR 文本、URI 都不代表像素已经送入模型。

PDF 原生文本的 `[page n]` 使用同一物理页顺序，包括封面与空提取页。文字页索引的惰性图像配方绑定来源摘要，首次渲染时核对实际页号和总页数与原生索引一致后冻结图像指纹。原文件路径的图像请求读取当前来源。PDFium 个别字体字形差异仍须结合图像诊断判断。

图像 artifact 与 attachment 归一化是两步：资源保存固定图像字节，当前 route 可再按附件能力归一化；结果只报告可观察到的实际尺寸。

## PDF 物理页图

Node worker 用屏幕显示语义绘制有效 CropBox、旋转、可见普通注释及静态表单外观，输出白底 PNG。完整页以部署 DPI 为目标，必要时在分配位图前按边长和像素预算缩小，编码超出 PNG 字节预算时继续缩小重试。受支持的页内裁剪只分配该选区的目标位图。裁剪使用 PDF 点坐标，偏移页框和旋转页的任意区域请求返回页映射错误。

原 PDF、Word 布局 PDF、演示稿布局 PDF 和工作簿打印 PDF 的物理页图使用同一套渲染参数、页号与页总数校验、超时、取消及图片产物检查。渲染缓存包含来源与 PDF 摘要、页号、有效预算、渲染身份，以及适用的 Office 转换身份。文本索引的图像叶、图像读取和 PNG 导出使用同一渲染入口。原 PDF 页图和原生文字均可在 Python 准备之前使用。

## 演示稿内嵌图片

`pptx-slide-reader.ts` 把每个源图片的对象 ID、源位置及可用的说明写入演示稿结构。`pptx-pictures.ts` 通过图片关系按需读取包内媒体，按源 SHA-256 和裁剪区域复用编解码结果，并按 PNG SHA-256 复用产物。通过像素解码和 PNG 校验且符合预算的原静态 PNG 可保留原字节。动画使用首帧并记录帧数。APNG 帧数从校验过的 `acTL` 读取，`fcTL` 指示默认图是否为动画首帧，独立默认图以 `renderedImage=default` 记录。变换先应用 EXIF 朝向，再应用 DrawingML `srcRect` 裁剪，未平铺图片的负边距在画布中填充透明像素。重新编码使用 PNG 自适应行过滤并受尺寸、像素量和字节预算约束。结构与图片清单通过图片序号关联，清单记录每次出现的来源或失败原因，像素文件使用结构产物写入后剩余的预算。

宿主核对清单、产物及资源预算，再为可读图片登记叶路径。`figures/<n>/meta.json` 包含可用的媒体 part、关系、源摘要、源格式、裁剪参数和 PNG 摘要。图片不可用时，阅读标记保留可用的源幻灯片定位。整张幻灯片图来自单独生成的布局 PDF。

## Word 保存图像

[word-images.ts](../../src/word-images.ts) 使用共享图片检查规划 DrawingML 图片和 OLE 保存预览，保留每次出现的独立源对象。首次读取时，[word-preview.ts](../../src/word-preview.ts) 核对源字节和计划，再生成 PNG。共享的 [office-static-png.ts](../../src/office-static-png.ts) 使用 sharp 解码 PNG、JPEG、GIF、TIFF 或 WebP 的首帧、使用 TypeScript 解码 BMP，并在 Windows 上通过系统 GDI+ 栅格化 WMF/EMF。Word 保存预览保留原像素方向，像素产物按来源摘要和规划尺寸复用。

位图保留解码后的原像素尺寸，调色板透明色与 alpha 转为 RGBA。解码前检查 `maxImagePixels` 像素量和 `maxImageDimension` 最大边长，重编码后按 `maxImageBytes` 检查 PNG 字节量（宿主 `DEFAULTS` 与 worker 回退值默认 32 MiB，worker 上限同为 32 MiB，宿主 attachment 能力可再压低）；超预算以 `IMAGE_BUDGET_EXCEEDED` 记录到对应对象。PDF 页渲染产物、内嵌图准备与 Word 静态图共用该键。

带物理 frame 的 placeable WMF/EMF 从源标头读取边界和物理尺度。Placeable WMF 使用每英寸逻辑单位，EMF 使用以百分之一毫米记录的物理 frame。策略 `word-metafile-300dpi-min256-v1` 的目标为 300 dpi，极小预览的最小长边为 256 px。实际分配画布之前，目标受 `maxImageDimension` 和 `maxImagePixels` 限制。Windows x64 和 ARM64 使用包管理器安装对应的可选 Koffi 预构建绑定。受监督的 Node Office 进程调用 Windows `gdiplus.dll` 和 `shlwapi.dll`，在确定尺寸的透明位图上播放经过记录边界检查的图元并生成 PNG。未裁剪且符合预算的输出直接复用原生 PNG。Office 进程仅在涉及图片的分支加载 sharp 并禁用其操作缓存，PPTX 单次解析暂存至多 4 MiB 原生 PNG 以复用兼容分支校验及图片出现位置的栅格结果。`doctor` 用同一 Office 进程渲染合成 WMF 并检查颜色和尺寸。[Microsoft GDI+ 说明](https://learn.microsoft.com/en-us/windows/win32/gdiplus/-gdiplus-loading-and-displaying-metafiles-use)

标准 WMF 没有物理 frame。`word-standard-wmf-window-1024-v1` 验证有界记录及单一正逻辑窗口，生成供原生解码器使用的 placeable wrapper；wrapper 的 inch 字段不作为源物理证据。该路径按逻辑宽高比请求最长边 1024 px，渲染前应用相同像素/尺寸预算。首次绘制后原点冻结；窗口、viewport、map mode、恢复/翻转映射及非 comment escape 均拒绝。敏感操作按低字节识别，窗口、escape 和 EOF 另要求规范函数号。EOF 后位于声明长度内外的全零 padding 合计至多 1 MiB，记录忽略字节数。源字节与摘要保持原件，provenance 使用 `wmf-window-logical-units` 和 `logicalBounds`，不生成源 DPI 或物理宽高。

源证据包含 `sourceFormat`、`sourceMediaType`、`sourceBytes`、`sourceSha256`、`isVector`、`sourceWidth/Height`、`sourceDimensionsBasis` 和可取得的 `sourceDpi`。Placeable WMF 按源 frame 和 72 dpi 计算默认栅格尺寸，EMF 从源头部读取原始设备边界，两者使用 `sourceDimensionsBasis=metafile-native-raster`。标准 WMF 使用逻辑窗口尺寸，位图使用 `decoded-pixels`。带物理 frame 的 `rasterization` 记录策略、目标 dpi、最小长边、目标与实际像素尺寸、实际 `dpiX/Y`、源物理宽高以及 `budgetLimited`，标准 WMF 记录逻辑边界、请求和实际像素尺寸以及预算限制。

`dpiX/Y` 以媒体自身物理 frame 计算，Word 声明的显示尺寸是另一份源信息。保存预览的字体和图形由当前 Windows 图形环境渲染；提高输出分辨率仍受字体可用性、原件中内嵌位图质量及原生解码器的实际支持范围约束。图像表达继续标记 `correctness=not-independently-verified` 与 `visualMatch=not-verified`。缺少原生 WMF/EMF 处理器或媒体解码失败时，该对象记录 `STATIC_IMAGE_UNAVAILABLE`，详情保留可识别格式、源摘要与大小、identify/decode 阶段及有界原因代码。

## Office 约束

Office 视觉路径从授权的只读快照读取输入，保留 OLE、ActiveX、宏部件、外部关系及保存的域结果。容器格式识别、资源预算、源版本、取消、访问权限和产物一致性继续校验，实际转换失败以错误和恢复入口展示。

Office 使用宿主 `office-kit` 服务（`ctx.officeKit`）。布局转换调用 `convert`，DOC/XLS/PPT 归一化调用 `convertTo`，显式工作簿重算调用 `recalculate`，区域图调用 `renderImages`。provider 掌管引擎、队列和按调用会话归属的临时输出。插件校验归一化及重算结果并保存有界私有副本，保留原件摘要。缺少 provider 或方法时，依赖该能力的操作返回相应的后端错误。原 PDF 的文字提取与页图直接由 Node PDFium 处理。

通过原文件路径打开 Word 时，资源登记使用当前 Office 服务公开的 generation。宿主更换转换器或字体配置后，再打开原文件会建立对应版本的布局。直接打开已登记的资源 URI 时，仍能读取该登记中已经保存的页图。

CFB 尾部 padding 修复只在可证明不改变任何声明 stream 时应用于转换副本，记录原件/副本 SHA-256 和添加字节数。原件保留原始字节。输入策略 `source-content-1` 参与资源、归一化与区域图缓存身份。原生导入器、字体替换及保存对象的实际可解析程度决定渲染结果；转换成功不等于排版或语义无损。

PPT/PPTX 图像按源幻灯片顺序选择。插件在私有副本中恢复隐藏幻灯片的可见状态，保留源顺序与隐藏信息，并核对布局 PDF 的实际页数。Word 图像使用布局 PDF 的物理页。工作簿 `page` 选择打印 PDF 的物理页，遵循打印范围与分页设置，渲染的公式值可能不同于保存缓存。

工作表区域图使用共享 provider 渲染显式选择的保存网格。需要显示隐藏内容时，插件在私有 XLSX 副本中准备该工作表及选区内的行、列，保留原工作簿。区域可以覆盖源打印范围外的单元格。渲染证据记录原工作表可见状态、恢复显示的行记录和列跨度、默认隐藏状态、筛选器处理和源文件及渲染副本摘要。原工作簿的物理打印页遵循保存的可见状态和打印设置。

区域图在兼容的 DSH Host 默认启用，可由 `enableWorksheetRangeImages: false` 关闭。请求使用精确 `sheet` 和闭合 A1 `range`，与 `page` 互斥。证据记录 A1 单元格坐标、PNG 的实际像素尺寸、有效请求 DPI 和图像摘要。超出单图预算的区域返回错误。[office-range-compatibility.ts](../../src/office-range-compatibility.ts) 检查实际运行的 Host，要求 Windows 或 Linux x64 且运行稳定版 Node `>=24.15.0`。

区域图指纹包含共享 provider 的 generation、兼容策略和执行进程的 Node 版本、平台及架构。运行时不兼容时，错误附带实际值、策略和不匹配字段。

测试入口见 [pdfium-public-reading.test.js](../../test/pdfium-public-reading.test.js)、[picture-resources.test.js](../../test/picture-resources.test.js)、[office.test.js](../../test/office.test.js)、[office-range.test.js](../../test/office-range.test.js) 和 [real-office.test.js](../../test/real-office.test.js)。
