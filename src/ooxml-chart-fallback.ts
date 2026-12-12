import { DEFAULT_CONFIG, nonnegativeConfigValue } from './config.js';
import {
  createWorkbookFormulaResolver,
  ooxmlChartNeedsFormulaFallback,
  type ChartLookupSheet,
  type OoxmlChartFormulaResolver,
} from './ooxml-charts.js';
import type { DocumentConfig } from './service-types.js';
import type { XmlNode } from './word-xml.js';
import { hasZipSignature } from './xlsx-zip.js';

export interface ChartFallbackResolverResult {
  resolveFormula?: OoxmlChartFormulaResolver;
  sourceWorkbookPart?: string;
}

export async function resolveEmbeddedChartWorkbookFormula(
  chartRoot: XmlNode,
  chartPart: string,
  readEmbeddedWorkbook: (chartPart: string) => Promise<{ part: string; bytes: Buffer } | undefined>,
  config: Partial<DocumentConfig>,
  signal?: AbortSignal,
): Promise<ChartFallbackResolverResult> {
  if (!ooxmlChartNeedsFormulaFallback(chartRoot)) return {};
  const maxBytes = nonnegativeConfigValue(config.maxChartFallbackBytes, DEFAULT_CONFIG.maxChartFallbackBytes);
  if (maxBytes === 0) return {};

  const embedded = await readEmbeddedWorkbook(chartPart).catch(() => undefined);
  if (!embedded || embedded.bytes.byteLength === 0 || embedded.bytes.byteLength > maxBytes) {
    return embedded?.part ? { sourceWorkbookPart: embedded.part } : {};
  }
  if (!hasZipSignature(embedded.bytes)) {
    return { sourceWorkbookPart: embedded.part };
  }

  try {
    const { readXlsxWorkbook } = await import('./xlsx-package.js');
    const fallbackConfig: DocumentConfig = {
      ...DEFAULT_CONFIG,
      ...config,
      maxInputBytes: Math.min(config.maxInputBytes ?? DEFAULT_CONFIG.maxInputBytes, maxBytes),
      maxEmbeddedDepth: 0,
    };
    const parsed = await readXlsxWorkbook(embedded.bytes, fallbackConfig, undefined, 'source-file', signal);
    const sheets: ChartLookupSheet[] = [];
    for (const sheet of parsed.book.sheets) {
      if (sheet.expanded && Array.isArray(sheet.cells)) {
        sheets.push({ name: sheet.name, cells: sheet.cells });
      }
    }
    if (!sheets.length) return { sourceWorkbookPart: embedded.part };
    return {
      resolveFormula: createWorkbookFormulaResolver(sheets),
      sourceWorkbookPart: embedded.part,
    };
  } catch {
    return { sourceWorkbookPart: embedded.part };
  }
}
