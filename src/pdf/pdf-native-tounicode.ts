import { cmapCodeValue, parsePdfCMap } from './pdf-native-cmap.js';
import type { CMapCodespace, CMapRule, PdfCMapDeclaration } from './pdf-native-cmap.js';

interface FontDeclaration {
  subtype?: string;
  encoding?: PdfCMapDeclaration;
  toUnicode?: PdfCMapDeclaration;
}

interface SourceCode { byteOffset: number; byteLength: number; sourceCode: string }
export type PdfToUnicodeCode = SourceCode & (
  { status: 'mapped'; text: string } | { status: 'unmapped' | 'invalid' | 'ambiguous' | 'unavailable' }
);
export type PdfToUnicodeDecoder = (bytes: Uint8Array) => PdfToUnicodeCode[] | undefined;

const MAX_OPERAND_BYTES = 100_000;
const MAX_OPERAND_UTF16 = 100_000;
const simpleFonts = new Set(['Type1', 'MMType1', 'TrueType', 'Type3']);
const utf16 = new TextDecoder('utf-16be', { fatal: true, ignoreBOM: true });

type CodeWidth = (bytes: Uint8Array, offset: number) => number;
const encodingWidths = new WeakMap<PdfCMapDeclaration, CodeWidth | null>();

function codeWidth(codespaces: CMapCodespace[]): CodeWidth {
  const byFirstByte = Array.from({ length: 256 }, (): CMapCodespace[] => []);
  for (const range of codespaces) {
    for (let first = range.low[0]!; first <= range.high[0]!; first++) byFirstByte[first]!.push(range);
  }
  return (bytes, offset) => {
    let length = 0, incomplete = false;
    for (const { low, high } of byFirstByte[bytes[offset]!]!) {
      const available = Math.min(low.length, bytes.length - offset);
      let index = 1;
      while (index < available && low[index]! <= bytes[offset + index]! && bytes[offset + index]! <= high[index]!) index++;
      if (index !== available) continue;
      if (available < low.length) incomplete = true;
      else if (length) return -1;
      else length = available;
    }
    return length && incomplete ? -1 : length;
  };
}

function encodingWidth(font: FontDeclaration): CodeWidth | undefined {
  if (font.subtype && simpleFonts.has(font.subtype)) return () => 1;
  if (font.subtype !== 'Type0') return;
  const { encoding } = font;
  if (!encoding) return;
  if ('name' in encoding && (encoding.name === 'Identity-H' || encoding.name === 'Identity-V')) {
    return (bytes, offset) => bytes.length - offset >= 2 ? 2 : 0;
  }
  const cached = encodingWidths.get(encoding);
  if (cached !== undefined) return cached ?? undefined;
  const cmap = parsePdfCMap(encoding, false);
  const width = cmap && codeWidth(cmap.codespaces);
  encodingWidths.set(encoding, width ?? null);
  return width;
}

interface RuleSegment { low: number; high: number; rule?: CMapRule }

function isNullPlaceholderRule(rule: CMapRule): boolean {
  const dest = rule.destination;
  if (!dest || !('base' in dest)) return false;
  return rule.low === rule.high && dest.base.every(byte => byte === 0);
}

function ruleSegments(rules: CMapRule[]): RuleSegment[] {
  const events = rules.flatMap(rule => [{ position: rule.low, start: true, rule }, { position: rule.high + 1, start: false, rule }]);
  events.sort((left, right) => left.position - right.position);
  const active = new Set<CMapRule>();
  const segments: RuleSegment[] = [];
  let previous = 0;
  for (const { position, start, rule } of events) {
    if (position !== previous && active.size) {
      let resolved: CMapRule | undefined;
      if (active.size === 1) {
        resolved = active.values().next().value;
      } else {
        const nonNull = [...active].filter(candidate => !isNullPlaceholderRule(candidate));
        if (nonNull.length === 1) resolved = nonNull[0];
      }
      segments.push({ low: previous, high: position - 1, rule: resolved });
    }
    if (start) active.add(rule);
    else active.delete(rule);
    previous = position;
  }
  return segments;
}

function ruleFor(segments: RuleSegment[], value: number): RuleSegment | undefined {
  let start = 0, end = segments.length;
  while (start < end) {
    const middle = start + Math.floor((end - start) / 2);
    const segment = segments[middle]!;
    if (value < segment.low) end = middle;
    else if (value > segment.high) start = middle + 1;
    else return segment;
  }
}

function decodeRule(rule: CMapRule, code: number): string | undefined {
  const { destination } = rule;
  if (!destination) return;
  const offset = code - rule.low;
  let bytes = 'array' in destination ? destination.array[offset] : destination.base;
  if (!bytes) return;
  if ('base' in destination && offset) {
    bytes = Uint8Array.from(bytes);
    const last = bytes.length - 1;
    const sum = ((bytes[last - 1]! << 8) | bytes[last]!) + offset;
    if (sum > 0xffff) return;
    bytes[last - 1] = sum >> 8;
    bytes[last] = sum & 0xff;
  }
  try {
    return utf16.decode(bytes);
  } catch (error) {
    if (error instanceof TypeError && (error as NodeJS.ErrnoException).code === 'ERR_ENCODING_INVALID_ENCODED_DATA') return undefined;
    throw error;
  }
}

interface LinearCodespace {
  byteLength: number;
  low: number;
  high: number;
}

function linearCodespaces(codespaces: readonly CMapCodespace[]): LinearCodespace[] {
  return codespaces.map(({ low, high }) => ({
    byteLength: low.length,
    low: cmapCodeValue(low),
    high: cmapCodeValue(high),
  }));
}

// Some PDF generators (notably Windows PScript5) emit ToUnicode codespace
// ranges as linear big-endian code bounds (e.g. <0003> <50AC>) rather than
// per-byte Cartesian rectangles. Once the font's Encoding has already framed
// the code to `byteLength`, accept an unambiguous same-width linear range.
function linearWidthMatch(ranges: readonly LinearCodespace[], byteLength: number, value: number): number {
  let matched = 0;
  for (const range of ranges) {
    if (range.byteLength === byteLength && range.low <= value && value <= range.high) {
      matched++;
      if (matched > 1) return -1;
    }
  }
  return matched === 1 ? byteLength : 0;
}

interface UnicodeMap { width: CodeWidth; linear: LinearCodespace[]; segments: RuleSegment[][] }
const parsedUnicodeMaps = new WeakMap<PdfCMapDeclaration, NonNullable<ReturnType<typeof parsePdfCMap>> | null>();
const unicodeMaps = new WeakMap<PdfCMapDeclaration, UnicodeMap | null>();

function parsedUnicodeMap(declaration: PdfCMapDeclaration | undefined) {
  if (!declaration) return;
  const cached = parsedUnicodeMaps.get(declaration);
  if (cached !== undefined) return cached ?? undefined;
  const parsed = parsePdfCMap(declaration, true);
  parsedUnicodeMaps.set(declaration, parsed ?? null);
  return parsed;
}

function compiledUnicodeMap(declaration: PdfCMapDeclaration | undefined): UnicodeMap | undefined {
  if (!declaration) return;
  const cached = unicodeMaps.get(declaration);
  if (cached !== undefined) return cached ?? undefined;
  const map = parsedUnicodeMap(declaration);
  const compiled = map && {
    width: codeWidth(map.codespaces),
    linear: linearCodespaces(map.codespaces),
    segments: Array.from({ length: 4 },
      (_, index) => ruleSegments(map.rules.filter(rule => rule.byteLength === index + 1))),
  };
  unicodeMaps.set(declaration, compiled ?? null);
  return compiled;
}

const CORRUPT_CONTROL = /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\ufffd]/u;

export function hasPdfToUnicodeMappings(declaration: PdfCMapDeclaration | undefined): boolean {
  return Boolean(parsedUnicodeMap(declaration)?.rules.length);
}

export type PdfToUnicodeInvalidReason = 'corrupt-tounicode' | 'partial-symbolic-tounicode';

export function auditPdfToUnicodeCMap(declaration: PdfCMapDeclaration | undefined,
  simple?: { codeToName: ReadonlyMap<number, string>; opaqueNames: ReadonlySet<string> }): PdfToUnicodeInvalidReason | undefined {
  const map = parsedUnicodeMap(declaration);
  if (!map || !map.rules.length) return undefined;
  let examined = 0;
  let totalMapped = 0;
  let controlMapped = 0;
  const targetCounts = new Map<string, number>();
  for (const rule of map.rules) {
    for (let code = rule.low; code <= rule.high && examined < 2048; code++, examined++) {
      const decoded = decodeRule(rule, code);
      if (decoded === undefined) continue;
      totalMapped++;
      if (CORRUPT_CONTROL.test(decoded)) controlMapped++;
      targetCounts.set(decoded, (targetCounts.get(decoded) ?? 0) + 1);
    }
    if (examined >= 2048) break;
  }
  if (controlMapped >= 2) return 'corrupt-tounicode';
  if ((targetCounts.get('\u00ff') ?? 0) >= 4) return 'corrupt-tounicode';
  if (totalMapped >= 16 && targetCounts.size / totalMapped < 0.55) return 'corrupt-tounicode';
  const compiled = simple && compiledUnicodeMap(declaration);
  if (!simple || !compiled) return;
  let mappedOpaque = 0, missingOpaque = 0, mappedNamed = 0;
  for (const [code, name] of simple.codeToName) {
    if (name === '.notdef') continue;
    const bytes = Uint8Array.of(code);
    const rule = compiled.width(bytes, 0) === 1 ? ruleFor(compiled.segments[0]!, code)?.rule : undefined;
    const mapped = rule !== undefined && decodeRule(rule, code) !== undefined;
    if (!simple.opaqueNames.has(name)) mappedNamed += Number(mapped);
    else if (mapped) mappedOpaque++;
    else missingOpaque++;
  }
  if (mappedNamed && (map.ordering === 'T1UV' && missingOpaque || missingOpaque >= 2 && !mappedOpaque)) {
    return 'partial-symbolic-tounicode';
  }
}

const misplacedTargets = new WeakMap<PdfCMapDeclaration, ((byte: number) => string | undefined) | null>();

// A one-byte simple font may carry a two-byte codespace with one-byte
// bfchar/bfrange entries. Keep those entries out of normal Unicode decoding.
// They can only corroborate a separately proven single-byte reading.
export function misplacedByteTargets(declaration: PdfCMapDeclaration | undefined) {
  if (!declaration) return;
  if (!misplacedTargets.has(declaration)) misplacedTargets.set(declaration, compileMisplacedTargets(declaration) ?? null);
  return misplacedTargets.get(declaration) ?? undefined;
}

function compileMisplacedTargets(declaration: PdfCMapDeclaration) {
  const map = parsedUnicodeMap(declaration);
  if (map?.codespaces.length !== 1 || map.codespaces[0]!.low.length !== 2
    || cmapCodeValue(map.codespaces[0]!.low) !== 0 || cmapCodeValue(map.codespaces[0]!.high) !== 0xffff
    || !map.rules.some(rule => rule.byteLength === 1)
    || map.rules.some(rule => rule.byteLength > 2 || rule.high > 0xff || !rule.destination)) return;
  const compiled = compiledUnicodeMap(declaration);
  if (!compiled) return;
  return (byte: number) => {
    const one = ruleFor(compiled.segments[0]!, byte)?.rule;
    if (!one) return;
    const text = decodeRule(one, byte);
    if (text?.length !== 1) return;
    const padded = ruleFor(compiled.segments[1]!, byte);
    if (padded && (!padded.rule || decodeRule(padded.rule, byte) !== text)) return;
    return text;
  };
}

export function pdfToUnicodeDecoder(font: FontDeclaration): PdfToUnicodeDecoder | undefined {
  const encoding = encodingWidth(font);
  if (!encoding) return;
  const map = compiledUnicodeMap(font.toUnicode);
  const unavailable = font.toUnicode ? 'unavailable' : 'unmapped';
  return bytes => {
    if (bytes.length > MAX_OPERAND_BYTES) return;
    const result: PdfToUnicodeCode[] = [];
    let outputLength = 0;
    for (let byteOffset = 0; byteOffset < bytes.length;) {
      const byteLength = encoding(bytes, byteOffset);
      if (byteLength <= 0) return;
      const value = cmapCodeValue(bytes, byteOffset, byteOffset + byteLength);
      const source = { byteOffset, byteLength, sourceCode: value.toString(16).toUpperCase().padStart(byteLength * 2, '0') };
      if (!map) result.push({ ...source, status: unavailable });
      else {
        let width = map.width(bytes, byteOffset);
        if (width === 0) width = linearWidthMatch(map.linear, byteLength, value);
        const segment = width === byteLength ? ruleFor(map.segments[byteLength - 1]!, value) : undefined;
        if (width !== byteLength) result.push({ ...source, status: width === -1 ? 'ambiguous' : 'invalid' });
        else if (!segment) result.push({ ...source, status: 'unmapped' });
        else if (!segment.rule) result.push({ ...source, status: 'ambiguous' });
        else {
          const text = decodeRule(segment.rule, value);
          if (text === undefined) result.push({ ...source, status: 'invalid' });
          else {
            outputLength += text.length;
            if (outputLength > MAX_OPERAND_UTF16) return;
            result.push({ ...source, status: 'mapped', text });
          }
        }
      }
      byteOffset += byteLength;
    }
    return result;
  };
}
