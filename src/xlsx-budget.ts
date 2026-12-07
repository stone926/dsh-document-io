import { DEFAULT_CONFIG } from './config.js';
import { aborted, DocumentError } from './errors.js';
import type { DocumentConfig } from './service-types.js';

const diagnostic = { stage: 'parse-workbook', backend: 'workbook' } as const;

export function xlsxCorrupt(message: string): never {
  throw new DocumentError('DOCUMENT_CORRUPT', message, { ...diagnostic, reason: 'package-invalid' });
}

export function xlsxTooLarge(message: string): never {
  throw new DocumentError('DOCUMENT_TOO_LARGE', message, { ...diagnostic, reason: 'workbook-budget-exceeded' });
}

export const workbookFailures = {
  corrupt: xlsxCorrupt,
  tooLarge: xlsxTooLarge,
  encrypted(message: string): never {
    throw new DocumentError('DOCUMENT_ENCRYPTED', message, { stage: 'inspect', backend: 'workbook' });
  },
};

export function boundedWorkbookLimit(value: number | undefined, fallback: number, maximum = Number.MAX_SAFE_INTEGER): number {
  if (value === undefined) return fallback;
  if (!Number.isSafeInteger(value) || value < 1 || value > maximum) {
    throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', `Workbook limit must be an integer between 1 and ${maximum}.`, diagnostic);
  }
  return value;
}

const counterPolicy = {
  xmlBytes: 'Workbook XML exceeds its cumulative byte budget.',
  xmlNodes: 'Workbook XML exceeds its element count budget.',
  objects: 'Workbook metadata XML nodes exceed their object budget.',
  storedCells: 'Scanned cell records exceed their budget. Choose a smaller sheet or range.',
  selectedCells: 'Selected stored cells exceed their budget. Choose a smaller sheet or range.',
  expandedFormulaBytes: 'Expanded shared formulas exceed their processing budget.',
  artifactBytes: 'Workbook IR exceeds its artifact budget. Choose a smaller sheet or range.',
  sharedStrings: 'Shared strings exceed their count budget.',
  sharedStringBytes: 'Shared strings exceed their byte budget.',
} as const;

type Counter = keyof typeof counterPolicy;

export class WorkbookBudget {
  private readonly totals: Partial<Record<Counter, number>> = {};
  private largestCellJson = 1;
  private readonly deadline: number;
  private readonly counters: Record<Counter, number>;
  readonly maxDepth: number;
  readonly maxTextChars: number;
  readonly maxSheets: number;
  readonly maxObjects: number;

  constructor(config: Partial<DocumentConfig>, private readonly signal?: AbortSignal, metadataOnly = false) {
    this.deadline = performance.now() + (metadataOnly ? config.metadataTimeoutMs ?? DEFAULT_CONFIG.metadataTimeoutMs
      : config.parseTimeoutMs ?? DEFAULT_CONFIG.parseTimeoutMs);
    this.maxDepth = boundedWorkbookLimit(config.maxXmlDepth, DEFAULT_CONFIG.maxXmlDepth);
    this.maxTextChars = boundedWorkbookLimit(config.maxXmlTextChars, DEFAULT_CONFIG.maxXmlTextChars);
    this.maxSheets = boundedWorkbookLimit(config.maxWorkbookSheets, DEFAULT_CONFIG.maxWorkbookSheets);
    this.maxObjects = boundedWorkbookLimit(config.maxWorkbookObjects, DEFAULT_CONFIG.maxWorkbookObjects);
    const xmlBytes = boundedWorkbookLimit(config.maxXmlBytes, DEFAULT_CONFIG.maxXmlBytes);
    this.counters = {
      xmlBytes,
      xmlNodes: boundedWorkbookLimit(config.maxXmlNodes, DEFAULT_CONFIG.maxXmlNodes),
      objects: this.maxObjects,
      storedCells: boundedWorkbookLimit(config.maxWorkbookCells, DEFAULT_CONFIG.maxWorkbookCells),
      selectedCells: boundedWorkbookLimit(config.maxSelectedCells, DEFAULT_CONFIG.maxSelectedCells),
      expandedFormulaBytes: boundedWorkbookLimit(config.maxViewBytes, DEFAULT_CONFIG.maxViewBytes),
      artifactBytes: boundedWorkbookLimit(config.maxArtifactBytes, DEFAULT_CONFIG.maxArtifactBytes),
      sharedStrings: boundedWorkbookLimit(config.maxSharedStrings, DEFAULT_CONFIG.maxSharedStrings),
      sharedStringBytes: boundedWorkbookLimit(config.maxSharedStringBytes, DEFAULT_CONFIG.maxSharedStringBytes),
    };
  }

  check(): void {
    aborted(this.signal);
    if (performance.now() > this.deadline) {
      throw new DocumentError('DOCUMENT_TIMEOUT', 'Workbook processing exceeded its time budget.', { ...diagnostic, retryable: true });
    }
  }

  remaining(key: Counter): number {
    return this.counters[key] - (this.totals[key] ?? 0);
  }

  get maxCellJsonBytes(): number { return this.largestCellJson; }

  addCellJson(bytes: number): void {
    this.add('artifactBytes', bytes + 1);
    this.largestCellJson = Math.max(this.largestCellJson, bytes + 1);
  }

  add(key: Counter, count = 1): void {
    if (count > this.remaining(key)) xlsxTooLarge(counterPolicy[key]);
    this.totals[key] = (this.totals[key] ?? 0) + count;
  }
}
