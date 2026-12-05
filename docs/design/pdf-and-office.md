# PDF 与 Office 的读取边界

## Office 队列中的文件归属

宿主可能在调用方取消后才打开排队的输入。每个等待者持有自己的快照，源信息检查与派生 PDF 绑定在同一授权别名上；相同内容可共享转换，另一来源仍须通过自己的检查。转换前的准备可能增大文件，因此队列按 provider 的输入预算预留容量。Cordis 每次查找服务可能给出不同的代理对象，缓存据 provider 的代次判断生命周期。公开类型也须能在只读 PDF、未安装 Office peer 的消费者项目中使用。[Office 输入适配](../../src/office-pdf-adapter.ts) · [provider 类型](../../src/office-provider.ts)

Office 转换器的诊断可能带有本地路径或原文。对外分类只匹配已核对的固定诊断，必要时提取已知数字子码；包裹异常的直接 cause 经过同一规则。这样错误可定位到失败阶段，同时控制暴露给读者的信息。[Office 诊断](../../src/office-errors.ts)

## 原生文字与字形证据

PDFium 的字形序号、文字范围的 UTF-16 偏移和投影中的行号分别计数。一个补充平面字符可能占两个原生条目，也有无文字范围的字形；原始文字按原偏移留作核对。去掉落在页边之外的整段字形时，保留幸存段间的一处原始分隔。嵌套表单的裁剪在相应坐标系中叠加，贝塞尔控制点的包围盒是保守的边界。页边内容的重排和丢失诊断依赖几何与文字证据。[文字提取](../../src/pdfium-engine.ts) · [裁剪](../../src/pdfium-engine-clip.ts) · [页内投影](../modules/resources-and-reading.md)

符号字体的可见名称可能是别名。识别嵌入字体时用临时复合字体取出 FreeType 的 PostScript 名称，普通 Type 1 可能会规范化该名称。Type 3 的字形来自 PDF 内容流；要按字体声明解码，仍需能验证的字体数据。原生字体缺失提示依据本机 Fontconfig 字库与已声明字体，只能报告可能的缺失。[字体身份](../../src/pdfium-engine-font.ts) · [字体诊断](../../src/pdfium-raster-font-warnings.ts)

私用码属于声明字体的局部约定。阅读层先建立字符与源字形或编码的对应关系，再比较这些规则给出的 Unicode 文本。可双向核对的 Unicode cmap 直接把字形与字符关联起来，因此优先于名称推导。实际绘制的编码字节也优先于从私用码和字体名推导出的字节。同级候选的固定取舍使复读结果稳定。诊断保留有分歧的读法，供读者核对。文献校勘可以确认特定文本的用字，需要字体层面的证据才能推广为跨文档映射。[解码规则](../modules/math-readability.md#字体绑定符号)

## PDFium 的生命周期与位宽

字体名和字体数据 API 的 `size_t` 由加载到的 PDFium 运行时决定。适配器在 Windows 原生模块传入 `bigint`，在 LP64 原生模块和 WASM 传入 `number`。名称长度转换为插件使用的 `number` 后再应用读入预算，数据长度指针按原生模块的 64 位或 WASM 的 32 位读取。[运行时适配](../../src/pdfium-engine-runtime.ts)

绑定的结构布局随 ABI 改变。原生 `FPDF_LIBRARY_CONFIG` v1 中版本号后是对齐的指针，字体路径数组在库的整个生命周期内保持有效。WASM 的 `FPDF_SYSFONTINFO` v1 是 32 位版本字段和八个指针槽。`FPDF_FORMFILLINFO` v2 使用 35 个按指针对齐的槽，版本与 `xfa_disabled` 位于第 0 和第 17 槽；空回调将表单渲染限制为静态外观。平台资产从实际加载器所在包解析，使 pnpm 隔离安装也能定位其可选依赖。[Linux 初始化](../../src/pdfium-linux-fonts.ts) · [WASM 字体映射](../../src/pdfium-wasm-fonts.ts) · [静态表单](../../src/pdfium-raster-bitmap.ts)

同一 TTC 可包含多张字面。Fontconfig 选择结果的低 16 位给出集合索引，还须核对语言和代表字形。WASM 提供集合数据时，PDFium 借完整集合与表零的长度差定位选中的字面。位图尺寸要在两个边长取整之后重新核对像素总数，特别是短边只有一像素的区域。[系统字体选择](../../src/pdfium-system-font-files.ts) · [位图尺寸](../../src/pdfium-raster-geometry.ts)
