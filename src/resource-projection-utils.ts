import { CONTINUATION_PREFIX } from './inline-markup.js';
import { formulaBreaks } from './office/formula-wrapping.js';
import { inlineTagBreaks, wordBoundary } from './office/inline-flow.js';
import type { TextResource, PublishedResource, ResourceReference, ResourceAlert } from './resource-types.js';
import type { Selection, LineBlock } from './grid-types.js';
import type { DocumentErrorOptions } from './errors.js';
import { DocumentError } from './errors.js';
import { extractionAlert, withCodeImpact } from './reading-semantics.js';
import { lineRange, type LineExtent } from './reading-facts.js';
import type { ParseMetadata } from './service-types.js';
import { isWorkbook } from './document-formats.js';

export const EXPORT_ORIGINAL = 'Use export with format="original"';

export const escapeHtml = (value: unknown) => String(value).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;');

export const split = (value: string | undefined) => value ? value.replace(/\n$/, '').split('\n') : [];
export const linesByteLength = (lines: readonly string[]) => lines.reduce((bytes, line) => bytes + Buffer.byteLength(line) + 1, 0);
export const linesBytes = (lines: string[]) => Buffer.from(lines.join('\n') + (lines.length ? '\n' : ''));

export const label = (format: string, page?: number, selection?: Selection | null) => selection?.sheet ? `worksheet ${selection.sheet}${selection.range ? ` ${selection.range}` : ''}` : page ? `${format === 'pdf' ? 'physical PDF page' : 'source slide'} ${page}` : isWorkbook(format) ? 'visible worksheets and worksheet inventory' : 'document body';

export const ref = (uri: string, name: string, kind = 'text', line?: number): ResourceReference => ({ label: name, uri, kind: kind === 'json' ? 'data' : kind, status: 'available', reason: null, inline: true, ...(line === undefined ? {} : { lines: [lineRange(line)] }) });
export const alert = (code: string, message: string, severity = 'warning', facts: Partial<ResourceAlert> = {}): ResourceAlert => withCodeImpact({ code, message, severity, ...facts });

export function readingExtractionAlerts(metadata: ParseMetadata): ResourceAlert[] {
  const alerts = (metadata.warnings ?? []).map(extractionAlert);
  return alerts;
}

export function fail(code: string, message: string, details: DocumentErrorOptions = {}): never { throw new DocumentError(`DOCUMENT_${code}`, message, details); }
export function positive(value: unknown, name: string): number { if (!Number.isSafeInteger(value) || typeof value !== 'number' || value < 1) fail('INVALID_ARGUMENT', `${name} must be a positive integer.`); return value; }

const resourceReferenceLine = /^(?:\[continued\] )?\[[^\]\n]*\]\s*docio:\/\/\S+$/;
const uriInText = /docio:\/\/\S{0,2048}/g;

export function* linePieces(line: string, max: number, continued = false, words = false) {
  let start = 0;
  let prefix = continued ? CONTINUATION_PREFIX : '';
  const tagBreak = words && line.length + prefix.length > max && line.includes('[')
    ? inlineTagBreaks(line, max - CONTINUATION_PREFIX.length) : undefined;
  const mathBreak = line.length + prefix.length > max && line.includes('$')
    ? formulaBreaks(line, max - CONTINUATION_PREFIX.length) : undefined;
  while (prefix.length + line.length - start > max) {
    let end = start + max - prefix.length;
    if (mathBreak) end = mathBreak(start, end);
    else if (words) end = wordBoundary(line, start, end, true);
    if (tagBreak) end = tagBreak(start, end);
    if (end <= start) fail('TOO_LARGE', 'The configured line budget cannot hold a reading view.');
    if (/^[\uDC00-\uDFFF]$/.test(line[end]!)) end--;
    if (end <= start) fail('TOO_LARGE', 'The configured line budget cannot hold a complete Unicode character.');
    yield { start, end, prefix };
    start = end;
    prefix = CONTINUATION_PREFIX;
  }
  yield { start, end: line.length, prefix };
}

// Generated annotations consist of clauses and short resource paths.
// Prefer a clause boundary, then whitespace, before splitting a long token.
export function* annotationPieces(text: string, width: number) {
  let start = 0;
  const continuation = width > 24 ? CONTINUATION_PREFIX : '';
  while (start < text.length) {
    let prefix = start ? continuation : '';
    if (prefix && text.length - start <= width && text.length - start + prefix.length > width) prefix = '';
    const end = start + width - prefix.length;
    if (end >= text.length) { yield prefix + text.slice(start); return; }
    const sample = text.slice(start, end + 1);
    const clause = Math.max(sample.lastIndexOf('; '), sample.lastIndexOf('· '));
    const cut = clause >= sample.length / 3 ? clause + 1 : sample.lastIndexOf(' ');
    let next = start + (cut > 0 ? cut : width - prefix.length);
    if (/^[\uDC00-\uDFFF]$/u.test(text[next]!)) next--;
    if (next <= start) fail('TOO_LARGE', 'The configured line budget cannot hold a complete Unicode character.');
    yield prefix + text.slice(start, next);
    start = next + Number(text[next] === ' ');
  }
}

interface WrappedFacts { extents?: LineExtent[]; located?: Pick<ResourceReference, 'lines'>[]; atomicLines?: Set<number> }
export function safeLines(lines: string[], max: number, blocks: LineBlock[] = [], facts: WrappedFacts = {}) {
  const result = [], starts = [1], unsplittable = new Set<string>();
  for (const [index, line] of lines.entries()) {
    if (typeof line !== 'string') fail('WORKER_PROTOCOL', 'Invalid reading projection.');
    if (line.length > max && (facts.atomicLines?.has(index + 1) || resourceReferenceLine.test(line))) {
      fail('TOO_LARGE', 'A resource marker cannot fit the configured line budget.');
    }
    if (line.length <= max) result.push(line);
    else for (const { start, end, prefix } of linePieces(line, max)) result.push(prefix + line.slice(start, end));
    starts.push(result.length + 1);
    if (line.length > max) {
      const whole = new Set([...line.matchAll(uriInText)].map(match => match[0]).filter(uri => uri.length <= max));
      const present = new Set([...result.slice(starts.at(-2)! - 1).join('\n').matchAll(uriInText)].map(match => match[0]));
      for (const uri of whole) if (!present.has(uri)) unsplittable.add(uri);
    }
  }
  for (const entry of [...blocks, ...(facts.extents ?? [])]) {
    const startLine = starts[entry.startLine - 1]!, endLine = starts[entry.endLine]! - 1;
    entry.startLine = startLine;
    entry.endLine = endLine;
  }
  for (const fact of facts.located ?? []) {
    if (fact.lines) fact.lines = fact.lines.map(range => lineRange(starts[range.start - 1]!, starts[range.end]! - 1));
  }
  return { lines: result, unsplittable: [...unsplittable] };
}

export function asText(resource: PublishedResource | undefined): TextResource {
  if (!resource || resource.type === 'image') fail('RESOURCE_TYPE_MISMATCH', 'This resource is not a text view.');
  return resource;
}
