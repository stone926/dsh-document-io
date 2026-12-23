# 存储、服务与生命周期

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| Workspace 服务、快照与任务编排 | [workspace-services.ts](../../src/workspace-services.ts)、[document-service.ts](../../src/document-service.ts)、[paths.ts](../../src/paths.ts) | [service.test.js](../../test/service.test.js) |
| 解析和渲染后端的模块摘要 | [module-digest.ts](../../src/module-digest.ts)、[package-root.ts](../../src/package-root.ts) | [module-digest.test.js](../../test/module-digest.test.js) |
| LRU 缓存、SingleFlight、锁与并发控制 | [cache.ts](../../src/cache.ts)、[lock-file.ts](../../src/lock-file.ts)、[bounded-tasks.ts](../../src/bounded-tasks.ts) | [service.test.js](../../test/service.test.js)、[supervisor.test.js](../../test/supervisor.test.js) |
| 持久注册表、分块 Payload 与内存缓存 | [resource-registry.ts](../../src/resource-registry.ts)、[resource-payloads.ts](../../src/resource-payloads.ts)、[decoded-states.ts](../../src/decoded-states.ts)、[addressed-files.ts](../../src/addressed-files.ts)、[stored-text.ts](../../src/stored-text.ts)、[presentation-evidence.ts](../../src/pptx/presentation-evidence.ts)、[presentation-picture-storage.ts](../../src/pptx/presentation-picture-storage.ts) | [resource-lifecycle.test.js](../../test/resource-lifecycle.test.js)、[alias-revisions.test.js](../../test/alias-revisions.test.js) |

## Workspace 存储布局

`WorkspaceServices` 按调用会话的绝对工作区路径懒创建 `DocumentService`，数据隔离在工作区 `.agents/docio/` 下：

| 目录（相对工作区） | 用途 | 卸载清理 |
| --- | --- | --- |
| `.agents/docio/cache/host-<pid>-<random>/` | 私有输入快照、作业暂存目录、本进程解析/渲染 LRU 缓存 | 卸载时移除自身目录 |
| `.agents/docio/resources/` | 公开别名索引、版本记录、私有 mount、源快照与内容寻址资源 | 持久保留 |
| `.agents/docio/export/` | 默认导出目录包 | 持久保留 |

模型图像附件由宿主 `ctx.attachments` 持久化。

## 快照、共享计算与缓存

- [module-digest.ts](../../src/module-digest.ts) 单次遍历 `dist/` 并按编译后的路径规则为 Word、Office、XLSX、电子书、PDF 文字和 PDF 渲染分别选取模块，按相对路径排序，将路径和文件内容计入后端指纹。Word 与 Office 共同计入两个 Worker 入口，Word 还计入 XLSX 入口。开发构建同时计入各后端对应的领域模块和共享文件（含共享标记模块 `line-marker.js`）。Word 和演示稿包含编号、墨迹、图元布局及 WMF 字符读取，演示稿还包含 EMF 段落与公式读取、文本颜色和上下标。工作簿、Word 和演示稿包含表格投影、公式符号和字体映射，电子书与这些后端共享地址模块。PDF 文字指纹包含 PNG 蒙版读取，PDF 渲染指纹包含轮廓解码和字符策略。Word、Office、XLSX 与 PDF 后端在进程内缓存实现摘要，电子书健康检查在每次请求时复核 Worker 文件并在读取失败时报告后端不可用。
- [input-snapshots.ts](../../src/input-snapshots.ts) 将临时输入绑定到工作区内的源对象。PDF 多页阅读与文本导出沿用调用已持有的快照，已登记版本在首次需要解析时按内容摘要验证并暂存输入。每个作业通过硬链接或复制取得独立目录下的文件，调用结束时移除共享临时目录。
- **输入快照与 1 字节鉴权快路径**：`DocumentService.snapshot` 先 `stat` 检查类型、版本与 `maxInputBytes`，按有界块复制并计算 SHA-256，完成后再次 `stat` 防止读取期间源变动；同一次调用内通过 `withInputSnapshot` 优先使用硬链接共享快照字节。`DocumentService` 同时维护有界（256 项 LRU）活跃版本索引 `(world, identity, version, size) → { hash, format }`：后续原生路径或 `docio://` 读取命中已知版本且源具备 `authorizeContent` 时，先执行 1 字节 `readByteRange` 实时内容权限探针与二次 `stat` 版本复核，通过后跳过整文件临时快照与全量 SHA-256 重算，仅在需新建 mount 时惰性物化快照；权限拒绝或版本变更立即失败并逐出旧条目。
- **共享计算（`SingleFlight`）**：同一来源安全身份、快照哈希、操作、选择、后端指纹与有效预算的并发请求合并为一个活动任务；单个 waiter 取消只退出等待，最后一个 waiter 取消才终止底层计算。
- **磁盘缓存（`ArtifactCache`）**：按 `cacheMaxBytes` 执行本进程 LRU 淘汰；`admit` 回调在读取产物前核对当前预算（如 PDF 页数、产物总字节与视图字节）。

## 注册表提交与内容寻址存储

- **跨进程锁**：`ResourceRegistry.locked` 与 `aliasLocked` 在文件锁内读写注册表指针，冲突重试采用 2–25 ms 有界递增退避，等待上限继承 `totalTimeoutMs`（超时返回 retryable `DOCUMENT_BUSY`）。死锁回收通过独立 reaper 锁并核对 owner 代次。
- **分块 Payload 树（`resource-payloads.ts`）**：`registry.json` 仅保存根 payload 引用，状态树按逻辑边界拆分为内容寻址的 `<sha256>.payload` 节点，节点写入由 `addressed-files.ts` 经暂存文件原子重命名并限制并发（`FILE_TASKS = 8`）；大文本与 JSON 经 `stored-text.ts` 透明 gzip 压缩。
- **内存状态缓存（`decoded-states.ts`）**：按 mount 绝对路径与根 payload 摘要缓存已校验状态的紧凑 JSON 文本，读取时解析出独立可变对象；总字符预算由 `workerIdleMemoryMb`（`0` 为禁用）推导，超限时按 LRU 淘汰。
- **演示稿打包证据**：`pptx/presentation-picture-storage.ts` 与 `pptx/presentation-evidence.ts` 将小图片和小证据块分别合并到有界的 `pptimg` / `pptevidence` 内容寻址分包中，读取时按偏移与 SHA-256 校验单片。

阅读恢复模式、规则版本与依赖映射参与阅读配方与文本解析缓存身份。请求按开始时的配置绑定，显式的历史地址则使用对应版本的配方。恢复模式切换后返回原模式可以复用兼容的派生产物，别名的版本号继续递增。
