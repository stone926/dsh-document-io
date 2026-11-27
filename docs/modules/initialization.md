# 启动与诊断

宿主加载 `dist/index.js`，将读取和导出适配器注册到对应的 DSH 工具作用域。首次文档操作按需建立工作区服务。依赖由插件包的 `dependencies`、`optionalDependencies` 及宿主 peers 提供。[宿主入口](../../src/index.ts)

`docio doctor` 报告插件版本、Node 版本、平台、架构、宿主 peer 状态和自检结果。自检通过实际工作进程提取二进制 DOC 的正文、读取 XLSX 的公式和缓存、读取 PPTX 的幻灯片、提取 PDF 原生文字和渲染页图。在 Windows x64、ARM64 上还校验生成的 WMF 像素。临时文档和工作进程在诊断结束时释放。OfficeKit 的布局、归一化和重算能力由实际宿主提供。[诊断实现](../../src/doctor.ts)
