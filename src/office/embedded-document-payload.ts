import { DEFAULT_CONFIG } from '../config.js';
import { identifyCfbDocument } from '../cfb/cfb-directory.js';
import { hasCfbSignature, openCfb, type CfbFile } from '../cfb/cfb-file.js';
import { isEmbeddedOfficeFilename, type EmbeddedOfficeFormat } from './embedded-office-artifacts.js';
import { DocumentError } from '../errors.js';
import { inspectDoc } from './legacy-office.js';
import { inspectPptRecords } from '../pptx/legacy-ppt.js';
import { inspectBiff, inspectBiffSheetNames, inspectStandaloneBiffChart, standaloneBiffChart, type StandaloneBiffChartSummary } from '../xlsx/legacy-xls.js';
import { compoundPackagePayload, type OlePackageWrapper } from '../pptx/pptx-ole-native.js';
import { pptxFailures } from '../pptx/pptx-package.js';
import { isXml, P } from '../pptx/pptx-xml.js';
import type { DocumentConfig } from '../service-types.js';
import { isWord } from '../word/word-package.js';
import { attr, readXml, readXmlTree, stopXml, XmlBudget } from '../word/word-xml.js';
import { WorkbookBudget } from '../xlsx/xlsx-budget.js';
import { identifyOfficePackage, type OfficeZipFormat } from '../xlsx/xlsx-opc.js';
import { isSpreadsheetNamespace } from '../xlsx/xlsx-xml.js';
import { hasZipSignature, XlsxZip } from '../xlsx/xlsx-zip.js';

const DC_NAMESPACE = 'http://purl.org/dc/elements/1.1/';
const PDF_SIGNATURE = Buffer.from('%PDF-');
const MAX_PDF_SCAN_BYTES = 65_536;
const MAX_CORE_XML_BYTES = 64 * 1024;
const MAX_SEMANTIC_STEM_CODEPOINTS = 48;

const DEFAULT_DOCUMENT_TITLE = /^(?:untitled|document\s*\d*|文档\s*\d*|presentation\s*\d*|演示文稿\s*\d*|powerpoint presentation|slide\s*\d*|幻灯片\s*\d*|book\s*\d*|工作簿\s*\d*|workbook\s*\d*|worksheet\s*\d*|microsoft\s+(?:word|excel|powerpoint)\b.*|adobe\s+acrobat\s+document)$/iu;
const DEFAULT_HOST_TITLE = /^(?:object|picture|image|graphic|shape|embedded(?:\s+\w+)*|oleobject|chart|drawing|document\s+icon|对象|图片|图像|图表|图形|形状|文本框|表格|microsoft\s+(?:word|excel|powerpoint)\b.*)\s*\d*$/iu;
const DEFAULT_SHEET_NAME = /^(?:sheet|chart|table|工作表|图表|feuil|tabelle|hoja|foglio|planilha|arkusz|лист)\s*\d*$/iu;

export interface DetectedEmbeddedPayload {
  format?: EmbeddedOfficeFormat;
  data: Buffer;
  wrapper?: OlePackageWrapper;
  archive?: XlsxZip;
  workbookPart?: string;
  originalFilename?: string;
  documentTitle?: string;
  sheetNames?: string[];
}

export interface DetectedStandaloneBiffChart {
  standaloneChart: true;
  chartTitle?: string;
  seriesLabels?: string[];
}

export function isStandaloneBiffChart(
  value: DetectedEmbeddedPayload | DetectedStandaloneBiffChart | undefined,
): value is DetectedStandaloneBiffChart {
  return Boolean(value && 'standaloneChart' in value && value.standaloneChart === true);
}

export interface EmbeddedNamingInput {
  format: EmbeddedOfficeFormat;
  digest: string;
  originalFilename?: string;
  documentTitle?: string;
  hostTitle?: string;
  sheetNames?: readonly string[];
}

function hasPdfSignature(data: Buffer): boolean {
  if (data.length < 32) return false;
  const headerWindow = data.subarray(0, Math.min(1024, data.length));
  const at = headerWindow.indexOf(PDF_SIGNATURE);
  if (at < 0 || at + 7 > headerWindow.length) return false;
  for (let i = 0; i < at; i++) {
    const byte = headerWindow[i]!;
    if (byte !== 0x20 && byte !== 0x09 && byte !== 0x0a && byte !== 0x0d && byte !== 0xef && byte !== 0xbb && byte !== 0xbf) {
      return false;
    }
  }
  const major = headerWindow[at + 5]!;
  const dot = headerWindow[at + 6]!;
  return (major === 0x31 || major === 0x32) && dot === 0x2e;
}

function cleanTitleText(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const collapsed = raw.replace(/[\u0000-\u001f\u007f]+/gu, ' ').replace(/\s+/gu, ' ').trim();
  if (!collapsed) return undefined;
  return collapsed.slice(0, 120);
}

function decodePdfLiteralTitle(raw: string): string {
  return raw
    .replace(/\\([()\\])/g, '$1')
    .replace(/\\n/g, ' ')
    .replace(/\\r/g, ' ')
    .replace(/\\t/g, ' ')
    .replace(/\\([0-7]{1,3})/g, (_, oct: string) => String.fromCharCode(parseInt(oct, 8)));
}

function decodePdfHexTitle(hex: string): string | undefined {
  const clean = hex.replace(/\s+/g, '');
  if (clean.length < 2) return undefined;
  const padded = clean.length % 2 === 1 ? `${clean}0` : clean;
  const bytes = Buffer.from(padded, 'hex');
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    const swapped = Buffer.allocUnsafe(bytes.length - 2);
    for (let i = 2; i + 1 < bytes.length; i += 2) {
      swapped[i - 2] = bytes[i + 1]!;
      swapped[i - 1] = bytes[i]!;
    }
    try {
      return new TextDecoder('utf-16le', { fatal: true }).decode(swapped);
    } catch {
      return undefined;
    }
  }
  return bytes.toString('latin1');
}

function extractPdfTitle(data: Buffer): string | undefined {
  const chunks: Buffer[] = [data.subarray(0, Math.min(MAX_PDF_SCAN_BYTES, data.length))];
  if (data.length > MAX_PDF_SCAN_BYTES) {
    chunks.push(data.subarray(Math.max(0, data.length - 32_768)));
  }
  for (const chunk of chunks) {
    const latin = chunk.toString('latin1');
    const literal = /\/Title\s*\(([^()\r\n]{1,240})\)/.exec(latin);
    if (literal) {
      const candidate = cleanTitleText(decodePdfLiteralTitle(literal[1]!));
      if (candidate && !DEFAULT_DOCUMENT_TITLE.test(candidate)) return candidate;
    }
    const hex = /\/Title\s*<([0-9A-Fa-f\s]{4,480})>/.exec(latin);
    if (hex) {
      const candidate = cleanTitleText(decodePdfHexTitle(hex[1]!));
      if (candidate && !DEFAULT_DOCUMENT_TITLE.test(candidate)) return candidate;
    }
  }
  return undefined;
}

async function readOpcCoreTitle(archive: XlsxZip, config: DocumentConfig): Promise<string | undefined> {
  const corePart = archive.physicalName('docProps/core.xml');
  if (!corePart) return undefined;
  const size = archive.size(corePart);
  if (size === undefined || size === 0 || size > MAX_CORE_XML_BYTES) return undefined;
  let titleText = '';
  try {
    const root = await readXmlTree(
      archive.read(corePart, Math.min(size, MAX_CORE_XML_BYTES)),
      new XmlBudget(pptxFailures, 256, Math.min(config.maxNestingDepth ?? 64, 32), 4096),
    );
    const stack = [root];
    while (stack.length) {
      const node = stack.pop()!;
      if (node.local === 'title' && (node.ns === DC_NAMESPACE || !node.ns)) {
        titleText = node.text;
        break;
      }
      for (let i = node.children.length - 1; i >= 0; i--) stack.push(node.children[i]!);
    }
  } catch {
    // Best-effort metadata read; ignore malformed core.xml.
  }
  const cleaned = cleanTitleText(titleText);
  return cleaned && !DEFAULT_DOCUMENT_TITLE.test(cleaned) ? cleaned : undefined;
}

async function zipPayload(
  data: Buffer,
  config: DocumentConfig,
  signal?: AbortSignal,
): Promise<{ format: OfficeZipFormat; archive: XlsxZip; workbookPart?: string; sheetNames?: string[]; documentTitle?: string } | undefined> {
  if (!hasZipSignature(data)) return;
  const archive = await XlsxZip.open(data, config, signal);
  const identified = await identifyOfficePackage(archive, new WorkbookBudget(config, signal, true), signal);
  if (!identified) return;
  const { format, part } = identified;
  let valid = false, observed = 0;
  const sheetNames: string[] = [];
  const maxNodes = format === 'xlsx' ? 2000 : 1;
  try {
    await readXml(archive.read(part, config.maxUncompressedBytes ?? DEFAULT_CONFIG.maxUncompressedBytes),
      new XmlBudget(pptxFailures, maxNodes, config.maxNestingDepth, 64 * 1024), {
        open(node) {
          if (!valid) {
            valid = format === 'docx' ? isWord(node, 'document') : format === 'pptx' ? isXml(node, P, 'presentation')
              : node.local === 'workbook' && isSpreadsheetNamespace(node.ns);
            if (!valid || format !== 'xlsx') return stopXml();
            return 'stream';
          }
          if (node.local === 'sheet' && isSpreadsheetNamespace(node.ns)) {
            const name = attr(node, 'name')?.trim();
            if (name && !/[\u0000-\u001f\u007f]/u.test(name)) {
              sheetNames.push(name.slice(0, 60));
              if (sheetNames.length >= 8) return stopXml();
            }
            return 'skip';
          }
          return 'stream';
        },
      }, bytes => {
        observed += bytes;
        if (observed > (config.maxUncompressedBytes ?? DEFAULT_CONFIG.maxUncompressedBytes)) pptxFailures.tooLarge('Embedded Office main XML header exceeds its byte budget.');
      });
  } catch (error) {
    if (!valid || !(error instanceof DocumentError) || error.code !== 'DOCUMENT_TOO_LARGE') throw error;
  }
  if (!valid) return;
  const documentTitle = await readOpcCoreTitle(archive, config);
  return {
    format,
    archive,
    ...(format === 'xlsx' && { workbookPart: part }),
    ...(sheetNames.length ? { sheetNames } : {}),
    ...(documentTitle ? { documentTitle } : {}),
  };
}

function cfbFormat(
  file: CfbFile,
  config: DocumentConfig,
): { format: EmbeddedOfficeFormat; sheetNames?: string[] } | DetectedStandaloneBiffChart {
  const format = identifyCfbDocument(file, true);
  const missing = () => new DocumentError('DOCUMENT_CORRUPT', 'Embedded Office CFB has no readable main stream.', { stage: 'parse' });
  let sheetNames: string[] | undefined;
  if (format === 'doc') inspectDoc(file);
  else if (format === 'xls') {
    const stream = file.stream('Workbook') ?? file.stream('Book');
    if (!stream) throw missing();
    if (standaloneBiffChart(stream)) {
      const summary: StandaloneBiffChartSummary | undefined = inspectStandaloneBiffChart(stream);
      return {
        standaloneChart: true,
        ...(summary?.title ? { chartTitle: summary.title } : {}),
        ...(summary?.seriesLabels.length ? { seriesLabels: summary.seriesLabels } : {}),
      };
    }
    inspectBiff(stream, Number.MAX_SAFE_INTEGER);
    sheetNames = inspectBiffSheetNames(stream, Number.MAX_SAFE_INTEGER);
  } else {
    const stream = file.stream('PowerPoint Document');
    if (!stream) throw missing();
    inspectPptRecords(stream, file.stream('Current User'));
  }
  return { format, ...(sheetNames?.length ? { sheetNames } : {}) };
}

function contentsPdfPayload(file: CfbFile): DetectedEmbeddedPayload | undefined {
  const stream = file.stream('CONTENTS');
  if (!stream?.size) return undefined;
  const bytes = stream.read(0, stream.size);
  if (!hasPdfSignature(bytes)) return undefined;
  const documentTitle = extractPdfTitle(bytes);
  return {
    format: 'pdf',
    data: bytes,
    wrapper: 'contents-stream',
    ...(documentTitle ? { documentTitle } : {}),
  };
}

export async function detectEmbeddedDocumentPayload(
  data: Buffer,
  config: DocumentConfig,
  signal?: AbortSignal,
): Promise<DetectedEmbeddedPayload | DetectedStandaloneBiffChart | undefined> {
  if (hasPdfSignature(data)) {
    const documentTitle = extractPdfTitle(data);
    return { format: 'pdf', data, ...(documentTitle ? { documentTitle } : {}) };
  }
  if (!hasCfbSignature(data)) {
    const packaged = await zipPayload(data, config, signal);
    if (packaged) return { ...packaged, data };
    return;
  }

  const compound = openCfb(data, { maxInputBytes: config.maxInputBytes, maxEntries: config.maxArchiveEntries });
  try {
    try {
      const detected = cfbFormat(compound, config);
      return 'standaloneChart' in detected ? detected : { ...detected, data };
    } catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_TYPE_MISMATCH') throw error;
    }

    const pdfContents = contentsPdfPayload(compound);
    if (pdfContents) return pdfContents;

    const content = compoundPackagePayload(compound);
    if (!content?.data.length) return;
    const { data: payload } = content;
    if (hasPdfSignature(payload)) {
      const documentTitle = extractPdfTitle(payload);
      return { ...content, format: 'pdf', ...(documentTitle ? { documentTitle } : {}) };
    }
    if (hasCfbSignature(payload)) {
      const nested = openCfb(payload, { maxInputBytes: config.maxInputBytes, maxEntries: config.maxArchiveEntries });
      try {
        const detected = cfbFormat(nested, config);
        return 'standaloneChart' in detected ? detected : { ...content, ...detected };
      } finally {
        nested.close();
      }
    }
    const zip = await zipPayload(payload, config, signal);
    return { ...zip, ...content };
  } finally {
    compound.close();
  }
}

function sanitizeSemanticStem(raw: string | undefined, format: EmbeddedOfficeFormat): string | undefined {
  if (!raw) return undefined;
  let cleaned = raw
    .replace(/[<>:"/\\|?*\p{Cc}\p{Cs}]+/gu, ' ')
    .replace(/\s+/gu, ' ')
    .trim();
  const suffix = `.${format}`;
  if (cleaned.toLowerCase().endsWith(suffix)) {
    cleaned = cleaned.slice(0, -suffix.length).trim();
  }
  cleaned = cleaned.replace(/^\.+|\.+$/gu, '').trim();
  if (!cleaned) return undefined;
  const chars = Array.from(cleaned);
  if (chars.length > MAX_SEMANTIC_STEM_CODEPOINTS) {
    cleaned = chars.slice(0, MAX_SEMANTIC_STEM_CODEPOINTS).join('').trim().replace(/\.+$/gu, '').trim();
  }
  return cleaned || undefined;
}

function semanticFilename(raw: string | undefined, format: EmbeddedOfficeFormat, rejectPattern: RegExp): string | undefined {
  const stem = sanitizeSemanticStem(raw, format);
  if (!stem || rejectPattern.test(stem)) return undefined;
  const candidate = `${stem}.${format}`;
  return isEmbeddedOfficeFilename(candidate) ? candidate : undefined;
}

export function chooseEmbeddedSemanticName(input: EmbeddedNamingInput): string {
  // L1: Explicit source filename (e.g. Ole10Native)
  if (input.originalFilename && isEmbeddedOfficeFilename(input.originalFilename)) {
    return input.originalFilename;
  }
  // L2: Embedded package document title (e.g. core.xml dc:title or PDF /Info /Title)
  const l2 = semanticFilename(input.documentTitle, input.format, DEFAULT_DOCUMENT_TITLE);
  if (l2) return l2;
  // L3: Host frame/shape title or non-default name
  const l3 = semanticFilename(input.hostTitle, input.format, DEFAULT_HOST_TITLE);
  if (l3) return l3;
  // L4: First non-default worksheet name for embedded workbooks
  if (input.sheetNames?.length) {
    for (const sheet of input.sheetNames) {
      const l4 = semanticFilename(sheet, input.format, DEFAULT_SHEET_NAME);
      if (l4) return l4;
    }
  }
  // Fallback (no L5 positional naming): 6-char short content fingerprint
  return `${input.digest.slice(0, 6)}.${input.format}`;
}

export function withNumericSuffix(filename: string, ordinal: number): string {
  if (ordinal <= 1) return filename;
  const dot = filename.lastIndexOf('.');
  if (dot > 0 && dot < filename.length - 1) {
    return `${filename.slice(0, dot)}-${ordinal}${filename.slice(dot)}`;
  }
  return `${filename}-${ordinal}`;
}
