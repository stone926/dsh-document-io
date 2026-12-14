# 配置与容量边界设计

源码入口：[config.ts](../../src/config.ts) · 相关模块：[宿主接入](../modules/host-contracts.md)

## 问题背景

文档解析天然面临资源边界问题（超大 PDF、高分辨率图像、深层嵌套 XML/HTML、巨型工作簿、多层嵌入 Office 文档）。早期实现把部分限制藏在服务内部默认对象中，或在子模块内用 `Math.min(config.x, HARDCODED)` 悄悄封顶。这导致两类体验问题：

1. **不可见、不可控**：用户在 DSH UI 调大了预算，请求却仍因底层硬编码上限失败。
2. **多源漂移**：同一个概念在适配层、服务层和解析器里出现不同名称或互相冲突的回退默认值。

## 设计决策与取舍

### 1. 配置单一事实来源 + 100% DSH UI 可见

- `src/config.ts` 中的 `DEFAULT_CONFIG` 与 `Config`（Schemastery `Schema.object`）定义配置默认值、英文说明与校验规则。包入口以 `DocumentSchema` 提供普通值，另以 `Config` 提供逐字段的即时引用。DSH 插件管理器中的组件配置页按用途分组，读取宿主的表单元数据进行展示与校验。
- **取舍**：放弃维持 `maxLines`/`maxLineChars`/`maxOutputBytes`/`maxSourceBytes` 等历史双套命名，统一收敛为与 `dsh-tool-fs` 及自身 Schema 一致的规范键名（`readLimit`/`readMaxLineLength`/`readMaxBytes`/`maxInputBytes`）。这样消除适配层转换逻辑，让 UI 看到的键名与内部生效键名完全一致。
- **底层微参数的处理**：二进制 DOC、XML 与图表等解析器内部细节不再设置独立局部天花板，统一受顶层必要防爆预算（`maxInputBytes`、`maxUncompressedBytes`、`maxArtifactBytes`、`maxArchiveEntries`、`maxNestingDepth`、`maxEmbeddedDepth`、`maxDocumentPages`、`maxRangeCells`、`maxImageBytes`、`maxImagePixels`）与端到端超时约束；仅保留模块级可选参数用于单元测试边界验证。

### 2. 移除静默封顶与重复限制，区分“用户防爆预算”“宿主限制”与“物理边界”

- **决策**：仅保留对内存爆炸、栈溢出、耗时超限或磁盘耗尽具有独立防御意义的顶层预算与阅读窗口参数；模型看图的单消息图片总数与总字节直接遵循 DSH 宿主 `ctx.attachments.imageLimits`，单行宽度与表格单元格预览统一跟随 `readMaxLineLength`，各子阶段超时统一继承端到端 `totalTimeoutMs` / `exportTimeoutMs`；无独立防御意义的局部小上限直接解除。
- **保留哪些非配置边界**：
  - **协议与标准硬边界**：例如 Excel A1 坐标上限（`XFD1048576`）、Node `setTimeout` 32 位上限（`2_147_483_647 ms`）、PDFium 32 位视口与输入长度上限（`0x7fffffff`）、单边图像物理上限（`65535 px`）、URI 最大长度（`2048` 字符）、IPC JSONL 帧大小（`64 KiB`，大载荷走私有文件）。
  - **优雅降级阈值**：例如单公式 OMML 深度（`128`）与单公式源 XML 字节（`1 MB`）低于整篇文档的 `maxNestingDepth`（默认 `256`），让单个异常公式局部降级（`[OMML nesting limit]`），不阻断整篇 Word/PPTX 文档的阅读。
  - **高压缩比 ZIP**：流式解压器实时检查 `maxUncompressedBytes` 与 `maxArtifactBytes` 保护解压总量。

### 3. Worker 堆内存采用“自动推导 + 显式覆写”

- **决策**：提供 `workerMemoryLimitMb`（默认 `0`）。为 `0` 时由 `resolveWorkerHeapMb` 根据用户的 `maxArtifactBytes` / `maxImageBytes` 自动按需伸缩；设为正整数时直接按用户指定的 MiB 生效。
- **取舍**：普通用户无需理解 V8 堆内存公式，调大文档体积预算时 Worker 内存自动跟上；内存受限环境或超大文档场景下，高级用户又能精确控制每个 Worker 的 V8 堆上限。

### 4. 配置变更必须驱动缓存与指纹失效

- **决策**：所有会影响输出内容的配置项（包括 `maxEmbeddedDepth`、`readMaxLineLength`、`renderDpi`、`maxNestingDepth`、`maxRangeCells`、`maxImageBytes`、`maxImagePixels` 等）均纳入对应 Worker 的解析/渲染指纹或资源阅读配方（`ReadingRecipe`）。
- **取舍**：牺牲配置变更后的旧缓存命中率，换取用户在 UI 修改限制后立即获得符合新配置的结果，避免命中旧配置产出的截断或低分辨率缓存。
