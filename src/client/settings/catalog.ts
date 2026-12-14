import type { DocumentConfig } from '../../config.js';

export type FieldKey = Exclude<keyof DocumentConfig, 'grid'> | `grid.${keyof DocumentConfig['grid']}`;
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
  group('common', '常用', 'General',
    section('文字与图片', 'Text and images',
      field('recoveryMode', '字符恢复模式', 'Character recovery', '严谨模式保留无法确认的字符编码。启发式模式会根据线索推断部分字符，结果可能与原图不同'),
      field('renderDpi', '默认渲染分辨率', 'Default resolution', '用于 PDF 页面、幻灯片和工作表区域。分辨率越高，图片越清晰，内存占用也越大', 'DPI'),
      field('enableWorksheetRangeImages', '工作表区域截图', 'Worksheet images', '允许通过 OfficeKit 将指定的 Excel 单元格区域渲染成图片')),
    section('默认读取窗口', 'Default reading window',
      field('documentReadBytes', '单次读取目标大小', 'Target read size', '未指定行数时，按此大小分段返回正文。单次响应仍受文本上限约束'),
      field('readLimit', '单次读取行数上限', 'Lines per read', '限制一次 read 调用最多返回的行数'))),
  group('reading', '读取与搜索', 'Reading and search',
    section('文本返回', 'Text responses',
      field('readMaxBytes', '单次文本响应上限', 'Text per response', '限制一次 read 返回的文本总大小'),
      field('readMaxLineLength', '单行长度上限', 'Line length', '按 UTF-16 代码单元计算每行最大长度'),
      field('maxContextLines', '搜索上下文行数', 'Search context', '每个匹配结果前后各自最多附带的行数')),
    section('文档范围', 'Document scope',
      field('maxDocumentPages', '整篇读取与导出页数', 'Pages per document', '限制整篇读取或多页导出时处理的页数或幻灯片数'),
      field('maxViewBytes', '单个视图大小', 'View size', '限制生成的文档视图大小，也限制搜索纯文本时的单行大小'),
      field('maxEmbeddedDepth', '嵌入文档深度', 'Embedded document depth', '允许逐层打开嵌套 Office 文档的层数。设为 0 关闭嵌套提取'))),
  group('pdf', 'PDF', 'PDF',
    section('长文档分段', 'Long documents',
      field('pdfFirstPageThreshold', '启用分段的页数', 'Long PDF threshold', '达到此页数时，默认按页分段并提示续读。设为 0 关闭'),
      field('pdfWindowPages', '每次返回页数', 'Pages per window', '长 PDF 自动分段和开放式续读时，每次最多读取的物理页数')),
    section('文字与附件', 'Text and attachments',
      field('lineWidth', '正文折行宽度', 'PDF wrap width', 'PDF 原生文本的目标行宽，按 UTF-16 代码单元计算'),
      field('pdfGlyphRunMin', '未解析字符合并阈值', 'Unresolved glyph grouping', '同一字体下连续多少个未解析字符合并为十六进制串。设为 0 关闭'),
      field('maxPdfPageImages', '每页图片对象数', 'Image objects per page', '包括嵌套在表单内的图片对象'),
      field('maxPdfAttachmentTextBytes', '纯文本附件总大小', 'Text attachment size', '每份 PDF 可读取的纯文本附件总量。设为 0 关闭')),
    section('目录、批注与表单', 'Navigation, annotations and forms',
      field('maxPdfStructureNodes', '节点数量', 'Structure nodes', '检查目标位置、书签、批注和表单字段时访问的节点总数'),
      field('maxPdfStructureDepth', '结构深度', 'Structure depth', '目录和表单字段树允许的最大层数'),
      field('maxPdfStructureBytes', '结构数据大小', 'Structure data size', '限制导航、批注和表单记录序列化后的总大小'))),
  group('images', '图片限制', 'Image limits',
    section('每次读取', 'Per request',
      field('maxReadImages', '图片数量', 'Image count', '一次 read 或 read_image 返回的图片数，包含工作表分片'),
      field('maxReadImageBytes', '图片总大小', 'Combined image size', '一次调用返回的全部图片编码后的总大小')),
    section('每张图片', 'Per image',
      field('maxImageBytes', '图片文件大小', 'Encoded size', '限制单张渲染图或嵌入图片编码后的大小'),
      field('maxImagePixels', '像素总数', 'Total pixels', '限制图片宽度与高度的乘积', 'px'),
      field('maxImageDimension', '最长边', 'Longest side', '限制图片的宽度和高度', 'px'))),
  group('tables', '表格与工作簿', 'Tables and Excel',
    section('表格显示', 'Table display',
      field('grid.maxCellCharacters', '单元格内联字数', 'Inline cell length', '超过此长度时，在表格中提供完整内容的链接'),
      field('grid.maxMergeChecks', '合并区域检查次数', 'Merge checks', '检查表格与工作表合并单元格是否重叠时的操作上限')),
    section('工作表与选区', 'Sheets and ranges',
      field('maxWorkbookSheets', '工作表总数', 'Worksheets', '每个工作簿允许的工作表数量'),
      field('maxWorkbookCells', '工作簿非空单元格数', 'Stored cells', '在整个工作簿中最多扫描的非空单元格数量'),
      field('maxSelectedCells', '选区保留单元格数', 'Retained cells', '读取指定工作表或区域时保留的已存储单元格数'),
      field('maxRangeCells', '选区总面积', 'Selected area', '显式指定的各区域行数乘列数之和，包含空白格')),
    section('对象与共享字符串', 'Objects and shared strings',
      field('maxWorkbookObjects', '工作簿对象数', 'Workbook objects', '每个工作簿中处理的绘图、批注、表和图表等对象总数'),
      field('maxWorksheetRules', '每张表的规则数', 'Rules per sheet', '包括数据验证、条件格式、筛选列、数据透视表和表格'),
      field('maxDefinedNamesInIndex', '索引中的定义名称数', 'Defined names in index', '索引中最多列出的非内置名称。设为 0 隐藏'),
      field('maxSharedStrings', '共享字符串条目数', 'Shared string count', '限制 XLSX 共享字符串表的条目总数'),
      field('maxSharedStringBytes', '共享字符串总大小', 'Shared string size', '按 UTF-8 计算 XLSX 共享字符串表的总大小'))),
  group('office', 'Word 与图表', 'Word and diagrams',
    section('Word 文档', 'Word documents',
      field('maxWordObjects', '结构对象数', 'Word objects', '单个 Word 文档中提取的结构对象或二进制字段数量'),
      field('maxAltChunkBytes', '内嵌内容大小', 'Inline altChunk size', '每个 altChunk 中静态 HTML、纯文本或 DOCX 的大小。设为 0 关闭')),
    section('图表与 SmartArt', 'Charts and SmartArt',
      field('maxChartCells', '图表数据单元格数', 'Chart cells', '每个 Office 图表中提取的数据行数与列数的乘积'),
      field('maxChartFallbackBytes', '图表备用工作簿大小', 'Embedded chart workbook', '图表缺少缓存数据时可解析的内嵌工作簿大小。设为 0 关闭'),
      field('maxDiagramNodes', 'SmartArt 节点数', 'SmartArt nodes', '单个 SmartArt 图形中解析的节点数量'),
      field('maxDiagramConnections', 'SmartArt 连接数', 'SmartArt connections', '单个图形中解析的父子和同级连接数量'),
      field('maxDiagramDepth', 'SmartArt 层级深度', 'SmartArt depth', '提取 SmartArt 层级结构时遍历的最大深度')),
    section('流程图与连接线', 'Flowcharts and connectors',
      field('mermaidMaxNodes', 'Mermaid 节点数', 'Mermaid nodes', '超过上限时改用文本提纲或连接列表。设为 0 关闭 Mermaid'),
      field('mermaidMaxEdges', 'Mermaid 连线数', 'Mermaid edges', '限制流程图与 SmartArt 转为 Mermaid 时的连线数。设为 0 关闭'),
      field('mermaidMaxNodeChars', 'Mermaid 节点标签长度', 'Mermaid label length', '单个节点的标签过长时改用文本提纲'),
      field('connectorSnapToleranceEmu', '箭头端点吸附距离', 'Arrow snap distance', '推断 PPTX 未绑定箭头与图形边界的距离上限。设为 0 关闭，914400 EMU 等于 1 英寸', 'EMU'),
      field('connectorLabelDistanceEmu', '连线标签识别距离', 'Label distance', '短文本与 PPTX 连线中点的距离上限。设为 0 关闭标签关联', 'EMU'))),
  group('performance', '性能与缓存', 'Performance',
    section('任务与内存', 'Jobs and memory',
      field('maxQueuedJobs', '等待队列长度', 'Queued jobs', '每个工作区允许等待执行的文档任务数'),
      field('workerThreads', '原生计算线程数', 'Native threads', '传给文档工作进程的 OMP_NUM_THREADS，影响并行计算的 CPU 占用'),
      field('workerMemoryLimitMb', '工作进程堆内存', 'Worker heap limit', 'V8 老生代堆内存上限。设为 0 根据产物预算自动计算', 'MiB'),
      field('workerIdleMs', '空闲保留时间', 'Idle lifetime', '解析线程和 PDF 页面索引空闲后保留多久。设为 0 关闭复用'),
      field('workerIdleMemoryMb', '空闲内存阈值', 'Idle memory threshold', '堆与外部内存合计达到此值时释放解析线程。设为 0 关闭复用', 'MiB')),
    section('PDF 并行处理', 'PDF performance',
      field('pdfMaxWorkers', '并行任务数', 'Parallel PDF jobs', '包括主任务在内的 PDF 文本任务数。设为 1 顺序执行'),
      field('pdfPagesPerWorker', '每个任务的最少页数', 'Minimum pages per job', '平均每个文本任务至少处理的页数。总页数达到两倍时可并行提取'),
      field('pdfPageCacheMemoryMb', '页面索引复用阈值', 'PDF index memory threshold', '工作线程堆与外部内存合计低于此值时保留 PDF 索引。设为 0 关闭', 'MiB')),
    section('工作区缓存', 'Workspace caches',
      field('cacheMaxBytes', '解析与渲染缓存', 'Artifact cache', '每个工作区用于缓存解析和渲染结果的磁盘空间'),
      field('resourceStoreMaxBytes', '文档资源存储', 'Resource store', '达到上限后优先清理最久未使用且未被引用的资源。设为 0 关闭自动清理'),
      field('decodedStateCacheChars', '资源状态缓存字数', 'Decoded state cache', '内存中缓存的资源状态字符总数。设为 0 关闭缓存'))),
  group('timeouts', '超时', 'Timeouts',
    section('整次调用', 'Entire request',
      field('totalTimeoutMs', '读取总时限', 'Read timeout', '一次 read 或 read_image 从开始到结束的最长时间'),
      field('exportTimeoutMs', '导出总时限', 'Export timeout', '一次 export 从开始到结束的最长时间')),
    section('各处理阶段', 'Processing stages',
      field('parseTimeoutMs', '文档解析', 'Document parsing', '解析单个文档或工作簿的最长时间'),
      field('officeRenderTimeoutMs', 'Office 渲染', 'Office rendering', 'Office 版式转换或工作表区域渲染的等待时间'),
      field('pdfPageRenderTimeoutMs', 'PDF 单页渲染', 'PDF page rendering', '将单页 PDF 渲染为图片的最长时间'),
      field('pdfTextTimeoutMs', 'PDF 文本提取', 'PDF text extraction', '单次原生文本提取时限，仍受整次调用时限约束'),
      field('metadataTimeoutMs', '元数据请求', 'Metadata requests', '检查引擎、文档或旧格式的单次请求时限，不含等待排队时间'),
      field('lockTimeoutMs', '资源锁等待', 'Resource lock', '持久化文档资源或别名时等待锁的时间，仍受整次调用时限约束'))),
  group('limits', '文件与解析限制', 'File limits',
    section('文件与容器', 'Files and containers',
      field('maxInputBytes', '源文件大小', 'Input file size', '允许读取、渲染或导出的单个源文档大小'),
      field('maxArtifactBytes', '处理产物总大小', 'Generated artifacts', '一次解析、视图生成或导出操作产生的数据总量'),
      field('maxArchiveEntries', '容器条目数', 'Container entries', '检查或读取 ZIP、CFB 容器时允许的条目总数'),
      field('maxUncompressedBytes', '解压总大小', 'Uncompressed size', '展开 OOXML、EPUB 或 CFB 容器后的数据总量')),
    section('XML 与 HTML', 'XML and HTML',
      field('maxXmlBytes', '单个 XML 部件大小', 'XML part size', '文档中单个 XML 部件解压后的大小'),
      field('maxXmlDepth', '嵌套深度', 'Nesting depth', '限制 XML、HTML、CSS 导入和嵌套文档的层数'),
      field('maxXmlNodes', '元素总数', 'Element count', '每个文档解析的 XML 或 HTML 元素总数'),
      field('maxXmlTextChars', '文本节点长度', 'Text node length', '单个 XML 文本节点或页面提取的最大字符数')),
    section('资源隔离', 'Resource isolation',
      field('resourceNamespace', '资源命名空间', 'Resource namespace', '用于隔离 docio 资源别名。更改后，已有会话中的资源地址可能无法继续使用'))),
];

export type GroupId = typeof groups[number]['id'];
export const fields = groups.flatMap(group => group.sections.flatMap(section => section.fields));
