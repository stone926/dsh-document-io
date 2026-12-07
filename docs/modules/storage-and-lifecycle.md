# 存储、服务与生命周期

| 职责 | 主要源码 | 代表测试 |
| --- | --- | --- |
| Workspace 服务与计算编排 | [workspace-services.ts](../../src/workspace-services.ts)、[document-service.ts](../../src/document-service.ts)、[paths.ts](../../src/paths.ts) | [service.test.js](../../test/service.test.js) |
| 缓存、SingleFlight 与跨进程锁 | [cache.ts](../../src/cache.ts)、[lock-file.ts](../../src/lock-file.ts)、[bounded-tasks.ts](../../src/bounded-tasks.ts) | [service.test.js](../../test/service.test.js)、[supervisor.test.js](../../test/supervisor.test.js) |
| 持久注册表、分块 Payload 与内存解码缓存 | [resource-registry.ts](../../src/resource-registry.ts)、[resource-payloads.ts](../../src/resource-payloads.ts)、[decoded-states.ts](../../src/decoded-states.ts)、[addressed-files.ts](../../src/addressed-files.ts)、[stored-text.ts](../../src/stored-text.ts)、[presentation-evidence.ts](../../src/presentation-evidence.ts)、[presentation-picture-storage.ts](../../src/presentation-picture-storage.ts) | [resources-v4.test.js](../../test/resources-v4.test.js)、[alias-revisions.test.js](../../test/alias-revisions.test.js) |

## 服务边界

`WorkspaceServices` 懒创建每个绝对 session workspace 的 `DocumentService`，不退回插件安装目录或进程 cwd。模型主入口走 `readResource/readNavigation/renderResource/exportResource/resolveResource`，委托给 `DocumentResources`；服务的 `derive/render` 提供底层计算。

原文件调用先由 Node 识别授权来源的实际格式。解析和发布在同一来源版本上进行。在同一工作区中，独立任务可为已授权快照建立硬链接。原始 DOC 的字段、书签准备和源图请求通过工作区的 Office 子进程执行。DOC 的固定阅读分别记录 Office 布局和归一化能力的代次。归一化服务缺席时重复读取可复用原始正文图；服务出现后，原件路径绑定到新的阅读。公开的工作簿、演示稿和电子书读取直接把结果登记到资源库，转换副本按来源和 Office 代次缓存。演示稿图片按内容寻址，允许有界并发发布，共用同一份图片字节的引用复用同一次写入。

资源 URI 解析只读取注册表，后续使用记录格式选择后端并校验源摘要和权限。

## 三类 workspace 存储

| 位置（相对 workspace） | 所有者和用途 | 正常卸载 |
|---|---|---|
| `.agents/docio/cache/host-<pid>-<random>/` | 本服务的 jobs、输入快照和有界解析与渲染缓存 | 等待清理后移除自己命名空间 |
| `.agents/docio/resources-v7/` | 文档别名索引、内部 mount、源快照、注册表、已发布文本与图片 | 保留，不受解析 LRU 淘汰 |
| `.agents/docio/export/` | 默认实体 bundle；也可写用户指定新目录 | 保留 |

附件由 DSH attachment store 持久化。

## 快照、缓存与共享计算

`snapshot` 检查文件类型、版本及大小，有界读取实际字节并计算 SHA-256，再复查版本与大小，以发现读取期间的来源变动。宿主来源经文件系统提供者按至多 4 MiB 的字节窗口读取，并检查输入总量。短窗口恰好读到来源报告的大小时结束读取。worker 只读取私有输入。经原始路径的一次调用由 `withInputSnapshot` 暂存来源一次，绑定直接使用这份暂存。调用内各作业的 `snapshot` 在来源版本与暂存一致时以硬链接取得同一份字节并沿用其摘要，硬链接不可用时复制来源并重新计算摘要。目录和 artifact 读取检查符号链接、路径包含关系与大小预算。

`derive` 的缓存身份区分来源安全身份、快照、操作/选择、后端指纹、解析或渲染选项、crop 和归一化来源。格式转换后的 hash 与原件 hash 分开保存。

Office 阅读配方记录输入策略。二进制 DOC 使用 `doc-field-visibility-1`，其他 Office 格式使用 `source-content-1`。顶层别名可按当前策略重新绑定并保留选择路由。文本、图片和导出共用这段绑定逻辑。

PDF 全文的共享身份包含授权来源 identity/scope/world、source hash、来源版本、后端指纹、实际 `lineWidth`/`readMaxLineLength` 投影策略和 selection；offset/limit 不参与全文身份。页图渲染使用独立的缓存身份。相同字节来自不同授权来源或不同来源版本不会共享活动任务的取消及失败所有权。全部产物校验后一次提交 ready/sealed；每个读者仍复查来源版本和权限。

`ArtifactCache` 是本进程命名空间的 LRU，写入前按产物和 manifest 的总大小判断是否可缓存。旧 Office 归一化命中时固定缓存条目，将文件复制到请求的私有输入目录。文件系统支持时使用写时复制。`get` 的 `admit` 回调在读取任何产物之前取得条目的元数据和各产物的记录大小，它抛出的错误即为调用结果；PDF 全文命中缓存时据此核对页数、产物总字节和阅读文本字节预算。PDF 文本提取的各产物由 `readArtifactsWithin` 按顺序读取并共用 `maxArtifactBytes`：每份产物在读取前以文件大小核对自身上限与此前产物用剩的预算。`SingleFlight` 为相同计算聚合 waiter；单个取消只退出自己的等待，最后一个 waiter 离开才取消共同计算。

读取者完成格式检测与输入快照后才加入共享计算。仍在准备快照的请求不计入 waiter；已有 waiter 全部取消后，后续请求会建立新的计算。取消测试通过解析屏障和 waiter 加入事件控制顺序，并覆盖慢速快照，检查保留的共享输入及完成后的清理。

## 注册表提交

`findOrCreate` 按私有状态 key 查找内部随机 mount。`assignAlias` 把稳定公开别名指向当前 mount。顶层别名的身份按来源标识与执行 world 计算，PDF 另含会话 scope。首次分配依次尝试文件名、含父目录名的文件名、带数字序号的文件名，最多尝试 10000 个候选。已有别名指向同一身份及 mount 时只复查来源。登记新内容版本时，服务取得跨进程别名锁，在发布索引前再次核对来源版本。一次父演示稿提取验证了嵌入对象及其载荷后，也能更新该子文档的别名登记。

公开别名的持久记录保存当前版本、已登记版本的上界、来源字节是否曾改变，以及待显示变更提示和首次用法说明的状态。每条版本记录关联一个私有 mount 及来源摘要。来源字节变化时，索引登记或复用对应的私有 mount 并建立当前版本。当前版本的成功文档读取在别名锁内消费提示，版本列表、历史版本读取和导出保留待显示状态。版本列表依据一次读取的别名头，通过有界文件任务载入本窗口的版号记录。已登记来源字节的重复出现可复用同一私有 mount。

`publish` 校验同一路由的摘要，读取已发布叶、journal 和图片时核验对应内容。图片的内部 `renderIdentity` 保存渲染器、代次与尺寸的摘要，对外使用位置路径和渲染序号。

PPT/PPTX 的内嵌图按交付图像字节及媒体类型寻址。发布全文或单页时，[presentation-picture-storage.ts](../../src/presentation-picture-storage.ts) 在 mount 锁内复用已登记的图像位置，并把新图像合并成至多 4 MiB、且受 artifact 预算约束的 `pptimg` 文件。超过该分包上限的图像各自保存。注册表随资源叶提交图像的文件名、偏移和长度索引；URI 所指图片使用自身字节摘要。附件读取和导出按索引取得单张图像，核对所取区间的 SHA-256 以及单图的字节预算。

[presentation-evidence.ts](../../src/presentation-evidence.ts) 在同一 mount 锁内以内容摘要保存 PPT/PPTX 全文和单页的结构数据与来源映射。预算内使用紧凑 JSON，超过 64 KiB 的紧凑 JSON 拆成独立编码的块，合并写入至多 4 MiB、且受写入时 artifact 预算约束的 `pptevidence` 文件。读取时按位置和摘要校验每个块，并按当前部署的字节预算解码该块。紧凑 JSON 超过写入时的单产物预算时使用分块 payload 树。阅读叶和相应的 `data.json` 共享结构数据的引用。图片元数据、表格数据、嵌入文档清单和兼容性审计保存其结构值，由同一 JSON 格式化器按需生成行。窗口保留请求范围内的行和所选叶的总行数。根阅读叶保存正文行，续读修订使用该叶摘要，根 journal 记录完成计数。

Word 读取线程把行式源图和正文投影分别写到任务目录。`ResourceRegistry.putFile` 分块验证产物的 SHA-256 后按内容寻址保存，在 mount 锁内一起登记图与其正文。读取对象证据时，在同一次调用内复用生成该叶时已经核对的图；下次调用重新校验文件。

`locked` 在跨进程锁内加载和修改 registry，通过暂存文件替换提交；等待上限来自宿主 `lockTimeoutMs`（默认 120000 ms，与 `totalTimeoutMs` 同量级），超时返回 retryable 的 `DOCUMENT_BUSY`，调用方信号与总超时仍然生效。死锁恢复用独立 reaper 锁，重新核对 owner 代次后只清理退休锁，不能依据过期观察删除另一个进程的新锁。

`locked` 对 `journal.lines` 逐行增量计算 SHA-256；发布资源摘要按 `jsonBytes` 的缩进、属性顺序和字节语义分块计算：16K 字符以内的值、大数组中连续的这类元素各由一次原生序列化得到一块，更大的对象和数组逐成员展开；普通 JSON 数据以外的值（非普通对象、函数、symbol）始终逐成员展开。摘要计算不生成整份 JSON 字符串。`registry.json` 只保存 version、mount 和状态树的 payload 引用。状态中的正文、结构化数据、来源映射、资源目录和元数据由 `resource-payloads.ts` 编码为内容寻址的 JSON 树，每个节点按 SHA-256 命名为 `<digest>.payload`。数组、对象、长字符串和引用列表按逻辑边界分块，目标节点大小为 `min(64 KiB, maxArtifactBytes)`，每个实际节点仍受 `maxArtifactBytes` 约束。

同一 mount 内的相同大块正文和 IR 复用相同节点。文本资源的 `lines` 若逐行等于 `raw` 的缩进 JSON 表示，就保存从 `raw` 生成文本行的配方；包含额外内容或不同格式的行仍独立保存。读取按引用恢复数据并逐节点校验摘要，属性顺序、Unicode、空值和公开资源摘要保持一致。单次 JSON 序列化和解析只处理有界节点。

当前写入的字符串、数字、布尔值与空值直接使用 JSON 标量。对象、数组和分片继续使用带类型的节点，阅读叶指针可定位到同一节点中的成员。

一次 `ResourcePayloads.load` 按引用顺序深度优先解码：解码一个节点引用的子节点时，其后至多 7 个兄弟节点同时在读取并校验摘要（`FILE_TASKS` 为 8），子节点齐备后节点自身的解码不等待 I/O。已完成的节点解码在本次 `load` 内缓存，重复引用通过 `structuredClone` 得到独立可变值；解码路径上的节点被再次引用时判为无效树。`ResourcePayloads` 自身没有跨调用的缓存。

`ResourceRegistry` 按 mount 的绝对目录保留最近解码的状态（[decoded-states.ts](../../src/decoded-states.ts)）。保留项的键是 `registry.json` 指向的 payload 根名，也就是整棵状态树的摘要；保留的内容是已读取并逐节点校验过的状态的紧凑 JSON 文本，每次 `load` 从文本解析出一份独立的可变状态。指针未变时 `load` 只读取 `registry.json`，不再读取和校验节点文件；指针变化（本进程或其他进程提交了新状态）时重新读取整棵树并逐节点校验。`locked` 提交成功后以刚写入的状态更新保留项，提交失败时保留项仍对应未变的指针。同一插件实例的各工作区、基础服务和已绑定环境共享由 `decodedStateCacheChars`（默认 16 × 1024² 个 UTF-16 码元，0 为禁用）指定的预算，超出时淘汰最久未使用的 mount，单个状态超过上限时不保留。payload 树解码得到的值与所存状态的 JSON 值一致，是文本可以代替解码的前提。

节点以其 JSON 字节的 SHA-256 命名。`save` 的编码器取得名称后继续编码，节点文件由 [addressed-files.ts](../../src/addressed-files.ts) 的 `storeAddressed` 写入，同时在写的节点至多 8 个（[bounded-tasks.ts](../../src/bounded-tasks.ts)）；`save` 在全部节点写完后返回根节点名，任一节点失败时不再开始新的写入，等待在写的节点结束后抛出首个错误。`storeAddressed` 校验已有的同名普通文件。缺失或字节不符时先写入同目录的独占暂存文件，再原子重命名为摘要文件。同名的非普通文件会触发存储错误。同一进程内对同一文件的并发保存合并为一次写入。`putBytes` 的 artifact 与电子书图片 recipe、绑定索引、规范化 PNG 经同一函数保存。全部 payload 写完后才原子替换注册表指针。取消、预算超限或写入失败保留上一次注册表；未被引用的完整 payload 可能保留在 mount 目录，后续相同内容可复用。暂存文件在异常路径清理。

[stored-text.ts](../../src/stored-text.ts) 为 payload 节点及 `putBytes` 提交的 `.json`、`.lines` 产物选择存储编码。原文达到 4 KiB 且 gzip 压缩后至少缩小 15% 时保存压缩字节。读取通过 gzip 文件头识别编码，在预算内按尾部长度一次分配解压缓冲区，再校验原文字节摘要。资源名称、叶定位和读取修订沿用原文字节。`putFile` 保存 worker 交付的文件字节，位置读取通过原有偏移查找字节。Word worker 在校验原始 DOC 盘点 JSON 的摘要前解码存储字节。

持久资源命名空间为 `resources-v7`（`RESOURCE_NAMESPACE`），其他命名空间目录中的别名与版本登记需要从原文件重新建立。`load` 恢复完整内存状态，进程内对同一棵状态树的第二次及以后的 `load` 由保留的文本解析得到；电子书的文本叶与图片叶经绑定索引只装载选定叶（见 [ebooks.md](ebooks.md)），其余窗口读取装载完整状态；分块存储消除注册表聚合字节限制，但不消除解析、投影和完整状态恢复的内存占用。单个节点、源文件、worker 产物、阅读投影及导出仍各自受原有预算限制；持久 payload 没有自动垃圾回收。

PDF 固定文字、页索引和惰性页图绑定同一 source hash。首次渲染时冻结图片指纹，并核对实际 page/pageCount 与文本索引。来源或阅读配方改变时，新的表示发布到独立的 mount。持久资源的保留期由工作区存储决定。

测试入口：[service.test.js](../../test/service.test.js)、[resources-v4.test.js](../../test/resources-v4.test.js)、[supervisor.test.js](../../test/supervisor.test.js)。
