# 宿主接入与工具合同

## 源码导航

| 职责 | 源码入口 | 代表测试 |
| --- | --- | --- |
| 插件注册与统一配置 | [index.ts](../../src/index.ts)、[config.ts](../../src/config.ts) | [config.test.js](../../test/config.test.js)、[types/host-config.ts](../../test/types/host-config.ts) |
| 作用域挂载、只读注册表与变更保护 | [host/mount.ts](../../src/host/mount.ts)、[tool-registry.ts](../../src/tool-registry.ts)、[fiber-lifecycle.ts](../../src/fiber-lifecycle.ts)、[host/mutation-guard.ts](../../src/host/mutation-guard.ts) | [adapter.test.js](../../test/adapter.test.js) |
| 工具入口、参数与来源授权 | [host/read-tool.ts](../../src/host/read-tool.ts)、[host/image-tool.ts](../../src/host/image-tool.ts)、[host/export-tool.ts](../../src/host/export-tool.ts)、[host/request.ts](../../src/host/request.ts)、[host/source.ts](../../src/host/source.ts) | [host-contract.test.js](../../test/host-contract.test.js) |
| 展示规划、渲染与 v5 合同 | [presentation/](../../src/presentation/window.ts)、[resource-uri.ts](../../src/resource-uri.ts)、[contracts.ts](../../src/contracts.ts)、[contracts/](../../src/contracts/read-v5.schema.json) | [host-errors.test.js](../../test/host-errors.test.js)、[presentation-escape.test.js](../../test/presentation-escape.test.js) |

## 工具挂载与作用域协调

- `mountAdapters` 按父到子 agent scope 增量协调 `read`、`read_image`、`export` 的覆盖，并监听 `agent/created`、`agent/disposed`、`tools/change`。
- [tool-registry.ts](../../src/tool-registry.ts) 只读适配宿主 `ToolsService.layers`，保留底层注册对象身份及其 `when` 条件（见 [宿主注册兼容性](../known-limitations.md)）。子 agent 复用相同依赖的祖先绑定；同层已有其他提供者时不覆盖。
- `read` 对普通文本/普通图片直接委托给捕获的原工具定义；`read_image` 与 `read(view="image")` 对文档共用 `renderDocumentImage`。
- `host/mutation-guard.ts` 挂在 `fs/write-intent`、`fs/edit-intent`、`fs/delete-intent` 与 `tools/execute` 上，阻止普通文本工具写入、编辑或删除 `docio://` 路径、文档扩展名文件及已识别二进制文档（返回 `DOCUMENT_TEXT_WRITE_FORBIDDEN`）。

## 工具参数与返回值合同

| 参数（`read`） | 语义 |
| --- | --- |
| `file_path` | provider 路径、支持的 file URI 或绝对 `docio://` URI（已选定叶时拒绝叠加 `page`/`sheet`/`range`） |
| `view` | `auto` / `text` / `image` / `outline` |
| `pattern` | 1–200 码点字面搜索词；仅用于文档文本视图，与 `image`/`outline` 互斥 |
| `offset` / `limit` | 1-based 行偏移与返回行数上限（受 `readLimit` 约束）；图片视图拒绝 |
| `page` | 物理 PDF 页、源 slide 或 Office 打印页；与 `sheet`/`range` 互斥 |
| `sheet` / `range` | 精确工作表名与闭合 A1 矩形/单格；`range` 要求 `sheet` |

- 返回值为 `schemaVersion: 5` 的 `docio-text`、`docio-search`、`docio-outline`、`docio-image` 或 `docio-export`，由 `contracts.ts` 在执行返回前、渲染前和元数据投影时校验结构与字段不变量。参数说明集中在 `presentation/guidance.ts`。
- 文本输出默认按 `documentReadBytes`（16 KiB）选取窗口，整体响应受 `readMaxBytes`（50 KiB）约束；搜索（`presentation/search.ts`）与大纲（`presentation/outline.ts`）复用冻结叶行号与字节预算。
- 图片查看先经 `assertImageRoute` 核对当前模型 `inputModalities` 含 `image`，再按附件服务 `imageLimits` 与支持 MIME 提交 `attachments.saveImage`（无裁剪的受支持源图尽量保留原始字节）。

## 来源授权与版本提示

- `host/source.ts` 通过 `ctx.fs.resolve/stat/readByteRange` 构造有界只读 `Source`，`targetKey`、`resourceNamespace`（world）与会话 `scope`（PDF）共同标识来源。
- 源字节变化后，新当前版本的首次成功读取在 `<content>` 首行输出变更提示（该别名首次变化时附 `/versions` 用法一行），由文本、搜索、大纲和图像读取共享消费；`/versions` 列表、历史版本读取、导出与失败调用不消费。
- 所有文档调用异常统一经 `host/errors.ts` 的 `toHostError` 归一为 `HostDocumentError`（单行且 `<= 600` 码点，详细诊断在 `diagnosticDTO` 中）或宿主原生 `FsError`。
