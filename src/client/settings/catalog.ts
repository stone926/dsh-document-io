import type { DocumentConfig } from '../../config.js';

export type FieldKey = keyof DocumentConfig;
export type Locale = 'zh' | 'en';
export type Text = Record<Locale, string>;
export interface Field {
  key: FieldKey;
  label: Text;
  help: string;
  unit?: string;
}

function field(key: FieldKey, zh: string, en: string, help: string, unit?: string): Field {
  return { key, label: { zh, en }, help, unit };
}

function section(zh: string, en: string, ...fields: Field[]) {
  return { title: { zh, en }, fields };
}

function group<K extends string>(id: K, zh: string, en: string, ...sections: ReturnType<typeof section>[]) {
  return { id, title: { zh, en }, sections };
}

// Layout and translations only. Values, bounds and English help come from the Host form.
export const groups = [
  group('common', '常用与阅读', 'General and reading',
    section('文字与图片', 'Text and images',
      field('recoveryMode', '阅读恢复模式', 'Reading recovery', '严谨模式保留未确定的字符与结构。启发式模式还会根据线索恢复字符、版面和连线，跨文本框检索并补充目录摘录'),
      field('renderDpi', '默认渲染分辨率', 'Default resolution', '用于 PDF 页面、幻灯片和工作表区域。分辨率越高，图片越清晰，内存占用也越大', 'DPI')),
    section('阅读窗口', 'Reading window',
      field('documentReadBytes', '文档默认分段目标', 'Document read target', '未指定行数时文档正文的默认分段大小；设为 0 时跟随单次文本响应上限（普通文本始终使用响应上限）'),
      field('readMaxBytes', '单次文本响应上限', 'Text per response', '限制一次 read 返回的文本总大小，默认与 DSH 原生 50 KiB 一致'),
      field('readLimit', '单次读取行数上限', 'Lines per read', '限制一次 read 调用最多返回的行数，也作为搜索上下文行数上限'),
      field('readMaxLineLength', '单行长度上限', 'Line length', '按 UTF-16 代码单元计算单行折行宽度、搜索命中摘录长度与表格单元格内联预览长度'))),
  group('limits', '文档与图片限制', 'Document and image limits',
    section('文件与容器', 'Files and containers',
      field('maxInputBytes', '源文件大小', 'Input file size', '允许读取、渲染或导出的单个源文档大小'),
      field('maxUncompressedBytes', '解压总大小', 'Uncompressed size', '展开 OOXML、EPUB 或 CFB 容器后的数据总量'),
      field('maxArtifactBytes', '处理产物总大小', 'Generated artifacts', '一次解析、视图生成或导出操作产生的数据总量'),
      field('maxArchiveEntries', '容器条目数', 'Container entries', '检查或读取 ZIP、CFB 容器时允许的条目总数'),
      field('maxNestingDepth', '最大嵌套深度', 'Nesting depth', '限制 XML、HTML、CSS 导入、图表层级与 PDF 目录/表单树的最大递归深度'),
      field('maxEmbeddedDepth', '嵌入文档深度', 'Embedded document depth', '允许逐层打开嵌套 Office 文档的层数。设为 0 关闭嵌套提取')),
    section('页数与表格范围', 'Pages and ranges',
      field('maxDocumentPages', '整篇读取与导出页数', 'Pages per document', '限制整篇读取或多页导出时处理的页数或幻灯片数'),
      field('maxOverviewPanels', '总览图面板上限', 'Overview panel limit', '单张 read_image 总览图最多拼合的页数或区域数；设为 0 时跟随整篇页数与宿主单图尺寸上限'),
      field('pdfFirstPageThreshold', '长 PDF 分段页数', 'Long PDF threshold', '达到此页数时，默认按页分段并提示续读。设为 0 关闭'),
      field('maxRangeCells', '工作表选区总面积', 'Selected area', '显式指定的各区域行数乘列数之和，防止稀疏表格空白格爆炸')),
    section('单张图片', 'Per image',
      field('maxImageBytes', '单图文件大小', 'Encoded size', '限制单张渲染图或嵌入图片编码后的大小；模型看图总张数与总大小遵循 DSH 宿主附件限制'),
      field('maxImagePixels', '单图像素总数', 'Total pixels', '限制图片宽度与高度的乘积，防止高压缩比图像解码占用过多内存', 'px'))),
  group('performance', '性能与缓存', 'Performance and cache',
    section('并发与内存', 'Concurrency and memory',
      field('maxQueuedJobs', '等待队列长度', 'Queued jobs', '每个工作区允许等待执行的文档任务数'),
      field('pdfMaxWorkers', 'PDF 并行任务数', 'Parallel PDF jobs', '包括主任务在内的 PDF 文本提取任务数。设为 1 顺序执行'),
      field('workerMemoryLimitMb', '工作进程堆内存', 'Worker heap limit', 'V8 老生代堆内存上限。设为 0 根据产物预算自动计算', 'MiB'),
      field('workerIdleMs', '空闲保留时间', 'Idle lifetime', '解析线程和 PDF 页面索引空闲后保留多久。设为 0 关闭复用'),
      field('workerIdleMemoryMb', '空闲内存阈值', 'Idle memory threshold', '空闲线程、PDF 索引及解码状态缓存的驻留内存上限。设为 0 关闭复用', 'MiB')),
    section('工作区磁盘', 'Workspace storage',
      field('cacheMaxBytes', '缓存与资源存储上限', 'Cache and resource store', '限制每个工作区的解析缓存与持久化资源存储空间。设为 0 关闭自动清理'))),
  group('timeouts', '超时', 'Timeouts',
    section('端到端时限', 'End-to-end deadlines',
      field('totalTimeoutMs', '读取总时限', 'Read timeout', '一次 read 或 read_image 从开始到结束（含所有解析、渲染与锁等待阶段）的最长时间'),
      field('exportTimeoutMs', '导出总时限', 'Export timeout', '一次 export 从开始到结束（含所有转换与批量渲染阶段）的最长时间'))),
];

export type GroupId = typeof groups[number]['id'];
export const fields = groups.flatMap(group => group.sections.flatMap(section => section.fields));
