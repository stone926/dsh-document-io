import type { DocumentConfig } from './service-types.js';
import type { TextResource, ResourceAlert } from './resource-types.js';
import type { SearchField } from './view/find.js';
import { isPresentation, isWord } from './document-formats.js';
import { fail, linePieces } from './resource-projection-utils.js';

export type DocumentField = 'comment' | 'link';

export function documentField(route: string): DocumentField | undefined {
  const match = /^(?:(?:pages|slides)\/[1-9]\d*\/)?(comment|link)s\.txt$/u.exec(route);
  return match?.[1] as DocumentField | undefined;
}

export function fieldRoute(format: string, route: string, field: SearchField, page?: number): string | undefined {
  if (field !== 'comment' && field !== 'link') return;
  if (format !== 'pdf' && !isPresentation(format) && !isWord(format)) return;
  if (documentField(route) === field) return route;
  if (isWord(format) && (page || route !== 'reading.txt')) return;
  const reading = /^(?:(pages|slides)\/([1-9]\d*)\/)?reading\.txt$/u.exec(route);
  if (!reading) return;
  const unit = format === 'pdf' ? 'pages' : 'slides';
  if (reading[1] && reading[1] !== unit) return;
  const number = reading[2] ?? page;
  return (number ? unit + '/' + number + '/' : '') + field + 's.txt';
}

export interface FieldEntry { prefix: string; content: string; occurrences?: number }
export function fieldReading(selection: string, entries: Iterable<string | FieldEntry>,
  config: Pick<DocumentConfig, 'readMaxLineLength' | 'maxArtifactBytes'>, alerts: ResourceAlert[] = []): TextResource {
  let bytes = 0, itemCount = 0;
  const lines: string[] = [], blocks: NonNullable<TextResource['blocks']> = [];
  const clean = (s: string) => s.replace(/[\u0000-\u001f\u007f-\u009f\u061c\u200e\u200f\u2028-\u202e\u2066-\u2069]+/gu, ' ');
  for (const entry of entries) {
    const plain = typeof entry === 'string', startLine = lines.length + 1;
    itemCount += plain ? 1 : entry.occurrences ?? 1;
    const label = plain ? '' : clean(entry.prefix);
    const line = label + clean(plain ? entry : entry.content);
    for (const { start, end, prefix } of linePieces(line, config.readMaxLineLength, false, plain)) {
      const part = prefix + line.slice(start, end);
      bytes += Buffer.byteLength(part) + 1;
      if (bytes > config.maxArtifactBytes) fail('TOO_LARGE', 'Document field text exceeds the reading budget.');
      const number = lines.push(part);
      const fieldStart = prefix.length + Math.max(0, label.length - start);
      if (!plain && fieldStart) blocks.push({ startLine: number, endLine: number, fieldStart, ...(fieldStart >= part.length && { generated: true }) });
    }
    // Timing, diagram and bookmark rows have no field prefix. A wrapped
    // row is one searchable record, separate from its neighbours.
    if (plain) blocks.push({ startLine, endLine: lines.length });
  }
  if (!lines.length) {
    lines.push('[No ' + selection + ' extracted]');
    blocks.push({ generated: true, startLine: 1, endLine: 1 });
  }
  return { type: 'text', representation: 'document-fields', selection, lines, blocks, itemCount,
    references: [], alerts, processedUnits: 1, totalUnits: 1, sealed: true };
}
