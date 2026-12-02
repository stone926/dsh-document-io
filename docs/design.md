# 核心设计

模块入口见 [architecture.md](architecture.md)。

## 原则

- **一切皆文件** 通过 `read` + `docio://` 把文档操作抽象为读取，隐藏内部细节。
- **围绕读取和导出组织能力** `read` 把选定内容带入上下文，`export` 生成普通工具可使用的实体文件。
- **来源、解析事实、阅读投影分开** 原文件只读，原文件解析得到IR，IR投影得到最终输出的文本。

## 设计决策

以下设计是可变的，如果有更好的设计，可以重构

| 遇到的问题 | 决策与理由 |
| --- | --- |
| 宿主如何授权、共享任务和发布结果 | [运行时与宿主](design/runtime.md) |
| 如何保持阅读窗口、续读和证据定位一致 | [阅读投影](design/readings.md) |
| 如何解释源格式并限制转换损失 | [源格式与保真](design/source-fidelity.md) |
| PDF 字形、平台字体和 Office 转换输入依据什么证据 | [PDF 与 Office 的读取边界](design/pdf-and-office.md) |
| Word 的编号、XML 片段和字段结果如何保留来源 | [Word 的源位置、编号与投影](design/word.md) |
| 文档子进程 如何处理二进制、兼容分支和数学证据 | [Worker 解析](design/worker.md) |
| 如何验证宿主合同、部署、取消及私有语料 | [验证边界](design/verification.md) |

设计理由按上表归档。当前实现、字段及源码入口见 [架构与模块导航](architecture.md)。
