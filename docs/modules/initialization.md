# 启动与诊断

| 职责 | 源码入口 | 说明 |
| --- | --- | --- |
| 插件注册入口 | [src/index.ts](../../src/index.ts) | 导出 `name`、`inject`、`Config`、`apply`、`mountAdapters`，按 `resolveConfig` 初始化 `WorkspaceServices` 与工具适配器 |
| CLI 入口 | [src/cli.ts](../../src/cli.ts) | 提供 `docio doctor` 命令入口（`bin.docio`） |
| 诊断自检编排 | [src/doctor.ts](../../src/doctor.ts) | 报告版本、平台、peer 状态并调度各格式合成自检 |
| 合成自检夹具 | [src/doctor-binary-doc.ts](../../src/doctor-binary-doc.ts)、[src/doctor-presentation.ts](../../src/doctor-presentation.ts)、[src/doctor-workbook.ts](../../src/doctor-workbook.ts) | 构造二进制 DOC、PPTX、XLSX 合成样本 |

## 启动流程

宿主加载 `dist/index.js`，调用 `apply(ctx, config)` 完成 `resolveConfig(config)` 后创建 `WorkspaceServices` 并通过 `mountAdapters` 将读取与导出适配器挂载到对应的 DSH 工具作用域。首次文档操作按需为调用工作区建立 `DocumentService`。依赖由插件包的 `dependencies`、`optionalDependencies` 及宿主 `peerDependencies` 提供。

只更新 `recoveryMode` 时，插件在现有工作区服务上更新设置。读取、图像与导出入口在鉴权前取得本次请求的模式；显式版本地址在绑定后采用该版本的模式。

## 诊断自检（`docio doctor`）

`docio doctor` 报告插件版本、Node 版本、平台、架构、宿主 peer 状态和自检结果。自检通过实际工作进程提取二进制 DOC 正文、读取 XLSX 公式与缓存、读取 PPTX 幻灯片、提取 PDF 原生文字并渲染页图；在 Windows x64/ARM64 上额外校验 `generatedWindowsMetafile`，在全平台校验 `generatedMetafileSvg`。临时文档和工作进程在诊断结束时释放。OfficeKit 的布局、归一化和重算能力由目标 DSH 宿主确认。
