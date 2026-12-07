# 图片与 Office 渲染路径

## 源码导航

| 路径 / 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| PDF 物理页渲染与跨平台 PDFium 字体回退 | [pdf-worker-client.ts](../../src/pdf-worker-client.ts)、[pdf-worker.ts](../../src/pdf-worker.ts)、[pdfium-raster*.ts](../../src/pdfium-raster.ts)、[pdfium-engine-runtime.ts](../../src/pdfium-engine-runtime.ts)、[pdfium-system-font-files.ts](../../src/pdfium-system-font-files.ts)、[pdfium-linux-fonts.ts](../../src/pdfium-linux-fonts.ts)、[pdfium-wasm-fonts.ts](../../src/pdfium-wasm-fonts.ts) | [pdfium-public-reading.test.js](../../test/pdfium-public-reading.test.js)、[pdfium-raster-boundaries.test.js](../../test/pdfium-raster-boundaries.test.js) |
| 原始栅格检查、Sharp 按需加载与附件编码 | [original-image.ts](../../src/original-image.ts)、[image-delivery.ts](../../src/image-delivery.ts)、[attachment-image-encoder.ts](../../src/attachment-image-encoder.ts)、[sharp-runtime.ts](../../src/sharp-runtime.ts)、[sharp-installation.ts](../../src/sharp-installation.ts) | [original-image.test.js](../../test/original-image.test.js) |
| 演示稿与 Word 静态图、BMP 与 WMF/EMF 图元渲染 | [pptx-pictures.ts](../../src/pptx-pictures.ts)、[picture-resources.ts](../../src/picture-resources.ts)、[word-images.ts](../../src/word-images.ts)、[word-preview.ts](../../src/word-preview.ts)、[office-static-image.ts](../../src/office-static-image.ts)、[office-bitmap.ts](../../src/office-bitmap.ts)、[office-gdiplus.ts](../../src/office-gdiplus.ts)、[office-gdi-fonts.ts](../../src/office-gdi-fonts.ts)、[office-metafile-svg.ts](../../src/office-metafile-svg.ts) | [picture-resources.test.js](../../test/picture-resources.test.js)、[pptx-pictures.test.js](../../test/pptx-pictures.test.js)、[word-images.test.js](../../test/word-images.test.js)、[word-preview.test.js](../../test/word-preview.test.js) |
| 共享 `ctx.officeKit` 适配（布局 PDF、归一化、重算、幻灯片/工作表区域图） | [office-host.ts](../../src/office-host.ts)、[host-office-files.ts](../../src/host-office-files.ts)、[office-pdf-adapter.ts](../../src/office-pdf-adapter.ts)、[office-normalizer.ts](../../src/office-normalizer.ts)、[office-slide-renderer.ts](../../src/office-slide-renderer.ts)、[office-range-renderer.ts](../../src/office-range-renderer.ts)、[workbook-recalculator.ts](../../src/workbook-recalculator.ts) | [office.test.js](../../test/office.test.js)、[office-range.test.js](../../test/office-range.test.js)、[real-office.test.js](../../test/real-office.test.js) |

## 图像交付与预算规则

- 虚拟图像叶统一使用 `image.png` 路由；模型查看受 `renderDpi`、`maxImageBytes`、`maxImagePixels`、`maxImageDimension` 及宿主附件服务 `imageLimits` 共同约束。
- 无需裁剪的受支持内嵌源图（PNG/JPEG/WebP/GIF）优先直传原始字节与实际 MIME；需要裁剪、应用 EXIF 方向或格式转换时按需加载 Sharp 生成 PNG；显式 PNG 导出直接写出渲染 PNG，不依赖模型视觉能力。

## PDF 页图与图元渲染

- **PDF 物理页图**：原 PDF、Word 布局 PDF、演示稿布局 PDF 与工作簿打印 PDF 共用 PDFium 渲染管线（屏幕语义绘制有效 CropBox、旋转、可见注释与静态表单）；超像素或字节预算时逐步缩小重试。通过 `font-catalog.ts` + `font-sfnt.ts` 跨平台发现经 cmap 校验的 CJK 与数学/符号回退字体，并在渲染前后核对缺失字体告警。
- **WMF / EMF 静态预览**：Windows x64/ARM64 上由 Office 子进程经可选 Koffi 绑定调用 GDI+（配合 `office-gdi-fonts.ts` 进程私有字体注册与缺失符号字体重写）；其他平台或显式选择 `metafile-svg` 时转为有界 SVG 经 Sharp 栅格化。BMP 由纯 TypeScript（`office-bitmap.ts`）解码。

## 共享 `ctx.officeKit` 能力映射

| 能力 | 插件适配器 | 用途与核验 |
| --- | --- | --- |
| `convert` | `office-pdf-adapter.ts` | Office 转布局/打印 PDF（DOC 共用 `doc-field-visibility-preparation.ts` 副本），按 `generation` 缓存 |
| `convertTo` | `office-normalizer.ts` | 旧式 DOC/XLS/PPT 归一化为 OOXML，经 `validateNormalizedOffice` 校验 ZIP 结构与摘要 |
| `recalculate` | `workbook-recalculator.ts` | 显式 `recalculated/` 路由对 XLSX 副本重算，保留原公式与缓存对照 |
| `renderImages` | `office-slide-renderer.ts`、`office-range-renderer.ts` | 源幻灯片直接绘制（含隐藏页恢复，超范围/裁剪时回退布局 PDF）与精确工作表区域图（受 `enableWorksheetRangeImages` 开关控制，单图限制，可揭示选区内隐藏工作表/行列） |
