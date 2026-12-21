import type { WindowCandidate } from '../read-window-types.js';
import type { SourceDto } from '../resource-types.js';
import type { FrozenReading } from '../reading-navigation.js';
import type { ServiceArgs } from '../service-types.js';
import type { AdapterCaps } from '../config.js';
import { DocumentError } from '../errors.js';
import { documentField, fieldRoute } from '../document-fields.js';
import { isWorkbook } from '../document-formats.js';
import { resourceUri, readingContinuationUri, parseResourceUri, VERSION_HISTORY_ROUTE } from '../resource-uri.js';
import { parseWorksheetRoute } from '../xlsx/workbook-routes.js';
import { availablePageNumbers } from './intervals.js';
import type { WorksheetReference } from './worksheet-reference.js';
import type { Selection } from '../grid-types.js';
import type { Position, ViewPlan } from './plan.js';

type Target = Pick<ServiceArgs, 'page' | 'selection' | 'resourceUri'>;

// All methods refer to one bound revision. Callers iterate targets inside the snapshot lifetime.
export interface DocumentAccess {
  source: SourceDto;
  sourceHash?: string;
  readonly pageCount?: number;
  pdfPageCount?(): Promise<number>;
  read(target: Target, offset: number, limit: number): Promise<WindowCandidate>;
  freeze(target: Target): Promise<FrozenReading>;
  worksheets(references: WorksheetReference[]): Promise<Selection[]>;
}

/**
 * Read just enough of a bound document to learn its page/slide/layout count.
 * PDFs answer from their page index; other formats expose a known count or
 * seed it from the first reading unit.
 */
export async function documentPageCount(access: DocumentAccess): Promise<number | undefined> {
  const known = access.pageCount;
  if (typeof known === 'number' && Number.isSafeInteger(known) && known > 0) return known;
  const pdf = await access.pdfPageCount?.();
  if (typeof pdf === 'number' && Number.isSafeInteger(pdf) && pdf > 0) return pdf;
  const seed = await access.read({ page: 1 }, 1, 1);
  const total = seed.units?.total ?? seed.facts.unitTotal;
  return typeof total === 'number' && Number.isSafeInteger(total) && total > 0 ? total : undefined;
}

export interface DocumentLeaf {
  kind: 'document';
  index: number;
  hasNext: boolean;
  path: string;
  totalLines: number;
  reading: WindowCandidate | FrozenReading;
  slice(offset: number, limit: number): Promise<WindowCandidate>;
}

export interface FileLeaf {
  kind: 'file';
  index: 1;
  path: string;
  totalLines: number;
  previewLength: number;
  maxSearchBytes: number;
  stream: AsyncIterable<{ number: number; text: string }>;
  finish(): Promise<void>;
}

export type TextLeaf = DocumentLeaf | FileLeaf;

export interface ViewResources {
  path: string;
  source?: SourceDto;
  identity: string;
  replayPath: string;
  open(start: Position): AsyncIterable<TextLeaf>;
}

function sourceMismatch(): never {
  throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Reading resource does not belong to this document revision.');
}

export function documentResources(access: DocumentAccess, plan: ViewPlan, inputUri: string | undefined,
  caps: AdapterCaps): ViewResources {
  const { source } = access;
  const { mount, version } = source;
  const requested = inputUri ? parseResourceUri(inputUri) : undefined;
  const root = resourceUri(mount, '', version);
  const basisPrefix = [requested?.sourceBasis, requested?.contentBasis].filter(Boolean).join('/');
  const replayPath = requested?.route === VERSION_HISTORY_ROUTE ? requested.canonicalUri
    : requested?.nodeLevel === 'A' && basisPrefix
    ? root + '/' + basisPrefix
    : requested && requested.nodeLevel !== 'A' ? resourceUri(mount, requested.route, version) : root;

  const verify = <T extends WindowCandidate | FrozenReading>(reading: T) => {
    if (reading.source.mount !== mount || reading.source.version !== version
      || reading.source.displayPath !== source.displayPath) sourceMismatch();
    if (plan.field && documentField(reading.route) !== plan.field && (!isWorkbook(source.format) || !(parseWorksheetRoute(reading.route)?.kind === 'reading'
      || /^(recalculated\/)?reading\.txt$/u.test(reading.route)))) {
      throw new DocumentError('INVALID_ARGS', 'find.field requires a workbook, worksheet or range reading, or comment/link on a PDF, Word document or presentation.');
    }
    return reading;
  };

  async function openLeaf(target: Target, index: number, from: number): Promise<DocumentLeaf> {
    if (plan.field && !isWorkbook(source.format)) {
      const route = fieldRoute(source.format, requested?.route || 'reading.txt', plan.field, target.page);
      if (!route) throw new DocumentError('INVALID_ARGS', 'This document or resource does not expose the requested search field.');
      target = { ...target, resourceUri: resourceUri(mount, route, version) };
    }
    const first = plan.lines.find(range => range.end >= from);
    const start = Math.max(from, first?.start ?? 1);
    const slice = async (offset: number, limit: number) => verify(await access.read(target, offset, limit));
    const reading = plan.operation.kind === 'text'
      ? await slice(start, Math.min(caps.readLimit, (first?.end ?? Infinity) - start + 1))
      : verify(await access.freeze(target));
    return { kind: 'document', hasNext: false, path: readingContinuationUri(reading), totalLines: reading.totalLines, reading, slice, index };
  }

  async function* open(start: Position): AsyncIterable<DocumentLeaf> {
    const { selector } = plan;
    if (selector.kind === 'pages') {
      // The first requested unit supplies the actual page count, without forcing a full document extraction.
      const seed = access.pageCount ? undefined : await openLeaf({ page: selector.intervals[0]!.start }, 1,
        start.leaf === 1 ? start.line : 1);
      const count = access.pageCount ?? seed?.reading.units?.total ?? seed?.reading.facts.unitTotal;
      const pages = availablePageNumbers(selector.intervals, caps.maxDocumentPages, 'inspect', count);
      for (let index = start.leaf; index <= pages.length; index++) {
        const leaf = index === 1 && seed ? seed
          : await openLeaf({ page: pages[index - 1] }, index, index === start.leaf ? start.line : 1);
        yield { ...leaf, hasNext: index < pages.length };
      }
      return;
    }
    if (selector.kind === 'sheets') {
      const selected = await access.worksheets(selector.selections);
      const sheets = new Set(selected.map(area => area.sheet!));
      for (let index = start.leaf; index <= selected.length; index++) {
        const leaf = await openLeaf({ selection: selected[index - 1]! }, index, index === start.leaf ? start.line : 1);
        const context = 'searchContext' in leaf.reading && leaf.reading.searchContext;
        if (context && sheets.size > 1) {
          leaf.reading = { ...leaf.reading, searchContext: { ...context, scannedSheets: [...sheets],
            unreadSheets: context.unreadSheets?.filter(name => !sheets.has(name)) } };
        }
        yield { ...leaf, hasNext: index < selected.length };
      }
      return;
    }
    yield await openLeaf({}, 1, start.line);
  }
  return { path: source.displayPath, identity: requested?.route === VERSION_HISTORY_ROUTE ? root : replayPath, replayPath, source, open };
}
