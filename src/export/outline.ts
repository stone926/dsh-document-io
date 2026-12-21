import { Buffer } from 'node:buffer';
import { DocumentError } from '../errors.js';
import { distinctLeafAlerts } from '../reading-facts.js';
import { escapeHtml } from '../resource-projection-utils.js';
import type { SourceDto } from '../resource-types.js';
import type { ServiceArgs, Source } from '../service-types.js';
import type { WorkspaceServices } from '../workspace-services.js';
import { formatIntervals, pageNumbers, type Interval } from '../view/intervals.js';
import { createOutlineEntries } from '../view/outline.js';
import { defaultMainFileName } from './capabilities.js';
import type { PreparedExport } from './types.js';

export type OutlineExportFormat = 'text' | 'markdown' | 'html' | 'json';

/** One complete outline record shared by every exported outline representation. */
export interface OutlineExportEntry {
  /** Local source line number of the outline anchor. */
  line: number;
  /** Heading level from leading Markdown markers; 1 for other structural entries. */
  level: number;
  /** Stable local line anchor, e.g. `L12`. */
  anchor: string;
  /** Complete untruncated outline entry text. */
  text: string;
}

/** Structured JSON outline exported for `format="json"`. */
export interface OutlineExportDocument {
  kind: 'docio-outline';
  source: SourceDto;
  selection: string;
  entries: OutlineExportEntry[];
}

export interface PrepareOutlineExportOptions {
  service: WorkspaceServices;
  /** Bound source arguments: source, format (source format), workspace, signal and resource URI. */
  navigation: ServiceArgs & { workspace: string };
  format: OutlineExportFormat;
  /** Selected physical pages or source slides applied to the projected outline. */
  pages?: Interval[];
  /** Human-readable selection description stored in the export receipt and manifest. */
  selectionText: string;
  recalculated?: boolean;
  includeEvidence: boolean;
  /** Authorized source filename used to derive the default export filename. */
  sourceName: string;
  sourceFormat: string;
}

function headingOf(text: string): { level: number; content: string } | undefined {
  const match = /^(#{1,6})[ \t]+/u.exec(text);
  if (!match) return undefined;
  return { level: match[1]!.length, content: text.slice(match[0].length) };
}

function renderText(entries: readonly OutlineExportEntry[]): string {
  return entries.map(entry => `${entry.line}: ${entry.text}`).join('\n') + (entries.length ? '\n' : '');
}

function renderMarkdown(entries: readonly OutlineExportEntry[]): string {
  if (!entries.length) return '';
  const blocks = entries.map(entry => {
    const anchor = `<a id="${entry.anchor}"></a>`;
    const heading = headingOf(entry.text);
    return heading ? `${anchor}\n${entry.text}` : `${anchor}\n- ${entry.text}`;
  });
  return blocks.join('\n\n') + '\n';
}

function renderHtml(entries: readonly OutlineExportEntry[], title: string): string {
  const body = entries.map(entry => {
    const heading = headingOf(entry.text);
    if (heading) {
      const tag = `h${heading.level}`;
      return `<${tag} id="${entry.anchor}" data-line="${entry.line}">${escapeHtml(heading.content)}</${tag}>`;
    }
    return `<p id="${entry.anchor}" data-line="${entry.line}" data-level="${entry.level}" class="docio-outline-entry">`
      + `${escapeHtml(entry.text)}</p>`;
  }).join('\n');
  return `<!doctype html>\n<html><head><meta charset="utf-8"><title>${escapeHtml(title)}</title></head><body>\n`
    + `<main class="docio-outline">\n${body}${body ? '\n' : ''}</main>\n</body></html>\n`;
}

function entryAnchor(line: number): string {
  return 'L' + line;
}

/**
 * Project the complete outline of the bound reading into one of the four
 * outline-capable extraction formats. The reading is the same frozen outline
 * used by `read` (`outline` view); entries are untruncated and no window or
 * navigation hints are emitted.
 */
export async function prepareOutlineExport(options: PrepareOutlineExportOptions): Promise<PreparedExport> {
  const { service, navigation, format } = options;
  const frozen = await service.readNavigation({
    ...navigation,
    offset: 1,
    limit: undefined,
  });

  let selectedPages: Set<number> | undefined;
  if (options.pages !== undefined) {
    const units = frozen.units;
    if (!units || (units.kind !== 'page' && units.kind !== 'slide')) {
      throw new DocumentError('PAGE_TEXT_UNAVAILABLE', 'outline with pages applies only to PDF and presentation readings', { stage: 'export' });
    }
    selectedPages = new Set(pageNumbers(options.pages, Number.MAX_SAFE_INTEGER, 'export', units.total));
  }

  const entries: OutlineExportEntry[] = [];
  const scan = createOutlineEntries(frozen, { allowImageGuidance: false });
  for (const entry of scan(1, frozen.totalLines, 1)) {
    if (!entry) continue;
    if (selectedPages) {
      const span = frozen.units!.spans.find(item => entry.number >= item.startLine && entry.number <= item.endLine);
      if (!span || !selectedPages.has(span.unit)) continue;
    }
    const heading = headingOf(entry.fullText);
    entries.push({
      line: entry.number,
      level: heading?.level ?? 1,
      anchor: entryAnchor(entry.number),
      text: entry.fullText,
    });
  }

  const document: OutlineExportDocument = {
    kind: 'docio-outline',
    source: frozen.source,
    selection: options.selectionText,
    entries,
  };

  let data: Buffer;
  if (format === 'text') {
    data = Buffer.from(renderText(entries), 'utf8');
  } else if (format === 'markdown') {
    data = Buffer.from(renderMarkdown(entries), 'utf8');
  } else if (format === 'html') {
    data = Buffer.from(renderHtml(entries, defaultMainFileName(format, options.sourceName, options.sourceFormat).replace(/\.[^.]+$/u, '')), 'utf8');
  } else {
    data = Buffer.from(JSON.stringify(document, null, 2) + '\n', 'utf8');
  }

  const defaultName = defaultMainFileName(format, options.sourceName, options.sourceFormat);
  const evidenceFiles = options.includeEvidence
    ? [{ name: 'outline.json', data: Buffer.from(JSON.stringify(document, null, 2) + '\n', 'utf8'), encoding: 'utf8' as const }]
    : [];

  return {
    format,
    category: 'extract',
    source: frozen.source,
    representation: 'outline',
    selection: options.selectionText,
    defaultFileName: defaultName,
    main: defaultName,
    ...(options.recalculated ? { recalculated: true as const } : {}),
    mainFiles: [{ name: defaultName, data, encoding: 'utf8' }],
    assetFiles: [],
    assetRecords: [],
    evidenceFiles,
    coverage: {
      selectedProcessingComplete: true,
      projectionComplete: true,
      assets: 'not-applicable',
      semanticQuality: frozen.facts.quality === 'known-loss' ? 'known-loss' : 'not-verified',
    },
    alerts: distinctLeafAlerts(frozen.alerts),
  };
}

/** Selection description used by outline receipts and manifests. */
export function outlineSelectionText(pages: readonly Interval[] | undefined, rangeText: string | undefined): string {
  if (rangeText !== undefined) return 'range ' + rangeText;
  if (pages !== undefined) return 'pages ' + formatIntervals(pages);
  return 'whole document';
}

/** Source name for default outline filenames. */
export function outlineSourceName(source: Pick<Source, 'path'>): string {
  return source.path;
}
