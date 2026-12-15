import { DEFAULT_CONFIG } from '../config.js';
import { aborted, DocumentError } from '../errors.js';
import type { DocumentConfig } from '../service-types.js';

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

  constructor(config: Partial<DocumentConfig> & {
    maxXmlDepth?: number;
    maxXmlTextChars?: number;
    maxWorkbookSheets?: number;
    maxWorkbookObjects?: number;
    maxXmlBytes?: number;
    maxXmlNodes?: number;
    maxWorkbookCells?: number;
    maxSelectedCells?: number;
    maxSharedStrings?: number;
    maxSharedStringBytes?: number;
  }, private readonly signal?: AbortSignal, _metadataOnly = false) {
    this.deadline = performance.now() + (config.totalTimeoutMs ?? DEFAULT_CONFIG.totalTimeoutMs);
    const uncompressed = boundedWorkbookLimit(config.maxUncompressedBytes, DEFAULT_CONFIG.maxUncompressedBytes);
    const artifacts = boundedWorkbookLimit(config.maxArtifactBytes, DEFAULT_CONFIG.maxArtifactBytes);
    this.maxDepth = boundedWorkbookLimit(config.maxNestingDepth ?? config.maxXmlDepth, DEFAULT_CONFIG.maxNestingDepth);
    this.maxTextChars = boundedWorkbookLimit(config.maxXmlTextChars, artifacts);
    this.maxSheets = boundedWorkbookLimit(config.maxWorkbookSheets, Number.MAX_SAFE_INTEGER);
    this.maxObjects = boundedWorkbookLimit(config.maxWorkbookObjects, Number.MAX_SAFE_INTEGER);
    const xmlBytes = boundedWorkbookLimit(config.maxXmlBytes, uncompressed);
    this.counters = {
      xmlBytes,
      xmlNodes: boundedWorkbookLimit(config.maxXmlNodes, Number.MAX_SAFE_INTEGER),
      objects: this.maxObjects,
      storedCells: boundedWorkbookLimit(config.maxWorkbookCells, Number.MAX_SAFE_INTEGER),
      selectedCells: boundedWorkbookLimit(config.maxSelectedCells, Number.MAX_SAFE_INTEGER),
      expandedFormulaBytes: artifacts,
      artifactBytes: artifacts,
      sharedStrings: boundedWorkbookLimit(config.maxSharedStrings, Number.MAX_SAFE_INTEGER),
      sharedStringBytes: boundedWorkbookLimit(config.maxSharedStringBytes, uncompressed),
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
