# 启动与插件入口

| 职责 | 源码入口 | 说明 |
| --- | --- | --- |
| 插件注册入口 | [src/index.ts](../../src/index.ts) | 导出 `name`、`inject`、`Config`、`DocumentSchema`、`apply`、`mountAdapters`，按 `resolveConfig` 初始化 `WorkspaceServices` 与工具适配器 |

## 启动流程

宿主加载 `dist/index.js`，调用 `apply(ctx, config)` 完成 `resolveConfig(config)` 后创建 `WorkspaceServices` 并通过 `mountAdapters` 将读取与导出适配器挂载到对应的 DSH 工具作用域。首次文档操作按需为调用工作区建立 `DocumentService`。依赖由插件包的 `dependencies`、`optionalDependencies` 及宿主 `peerDependencies` 提供。

只更新 `recoveryMode` 时，插件在现有工作区服务上更新设置。读取、图像与导出入口在鉴权前取得本次请求的模式；显式版本地址在绑定后采用该版本的模式。
