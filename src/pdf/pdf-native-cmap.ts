import { PdfContentLexer, PdfSourceSyntaxError } from './pdf-native-declaration-lex.js';
import type { PdfContentToken } from './pdf-native-declaration-lex.js';

export type PdfCMapDeclaration = { name: string } | { stream: Uint8Array; useCMap?: string } | { unsupported: true };

export interface CMapCodespace { low: Uint8Array; high: Uint8Array }
export interface CMapRule {
  byteLength: number; low: number; high: number;
  destination?: { base: Uint8Array } | { array: (Uint8Array | undefined)[] };
}

interface CMap { codespaces: CMapCodespace[]; rules: CMapRule[]; ordering?: string }

export const PDF_CMAP_MAX_BYTES = 4 * 1024 ** 2;
const MAX_CODESPACES = 256;
const MAX_DESTINATION_BYTES = 512;
const invalidCMap = () => new PdfSourceSyntaxError('Unsupported or malformed PDF CMap');

export function cmapCodeValue(bytes: Uint8Array, start = 0, end = bytes.length): number {
  let value = 0;
  for (let index = start; index < end; index++) value = value * 256 + bytes[index]!;
  return value;
}

function sourceCode(token: PdfContentToken): Uint8Array {
  const bytes = token.kind === 'string' ? token.value.bytes : undefined;
  if (!bytes || !bytes.length || bytes.length > 4) throw invalidCMap();
  return bytes;
}

function destinationBytes(token: PdfContentToken): Uint8Array | undefined {
  const bytes = token.kind === 'string' ? token.value.bytes : undefined;
  if (bytes?.length && bytes.length % 2 === 0 && bytes.length <= MAX_DESTINATION_BYTES) return bytes;
}

function readRule(next: () => PdfContentToken, range: boolean): CMapRule {
  const first = sourceCode(next());
  const last = range ? sourceCode(next()) : first;
  const low = cmapCodeValue(first), high = cmapCodeValue(last);
  const rule: CMapRule = { byteLength: first.length, low, high };
  if (first.length !== last.length || low > high) throw invalidCMap();
  const token = next();
  if (range && token.kind === 'array') {
    if (token.value.length === high - low + 1) rule.destination = { array: token.value.map(destinationBytes) };
  } else {
    const base = destinationBytes(token);
    if (base) {
      const lastCodeUnit = (base[base.length - 2]! << 8) | base[base.length - 1]!;
      if (lastCodeUnit + (high - low) <= 0xffff) rule.destination = { base };
    }
  }
  return rule;
}

const blockEnds = {
  begincodespacerange: 'endcodespacerange', beginbfchar: 'endbfchar', beginbfrange: 'endbfrange',
} as const;

function readCMap(bytes: Uint8Array, unicode: boolean): CMap | undefined {
  const lexer = new PdfContentLexer(bytes);
  const next = () => {
    const token = lexer.read();
    if (!token || token.kind === 'operator' && token.value === 'usecmap') throw invalidCMap();
    return token;
  };
  const codespaces: CMapCodespace[] = [], rules: CMapRule[] = [];
  let inCMap = false, seenCMap = false, previous: PdfContentToken | undefined;
  let ordering: string | undefined, hasSystemInfo = false, systemInfoBeforeDictionary = false;
  for (let token = lexer.read(); token; token = lexer.read()) {
    const op = token.kind === 'operator' ? token.value : undefined;
    if (op === 'usecmap') throw invalidCMap();
    if (op === 'begincmap') {
      if (seenCMap) throw invalidCMap();
      inCMap = seenCMap = true;
    } else if (op === 'endcmap') {
      if (!inCMap) throw invalidCMap();
      inCMap = false;
    } else if (unicode && inCMap && op === 'def' && previous?.kind === 'dictionary' && systemInfoBeforeDictionary) {
      const value = previous.value.get('Ordering');
      ordering = !hasSystemInfo && value?.kind === 'string' && value.value.bytes.length <= 32
        ? Buffer.from(value.value.bytes).toString('latin1') : undefined;
      hasSystemInfo = true;
    } else if (op === 'begincodespacerange' || unicode && (op === 'beginbfchar' || op === 'beginbfrange')) {
      const count = previous?.kind === 'number' ? previous.value : -1;
      if (!inCMap || !Number.isSafeInteger(count) || count < 0 || count > bytes.length) throw invalidCMap();
      if (op === 'begincodespacerange' && codespaces.length + count > MAX_CODESPACES) throw invalidCMap();
      for (let index = 0; index < count; index++) {
        if (op === 'begincodespacerange') {
          const low = sourceCode(next()), high = sourceCode(next());
          const invalidRange = unicode
            ? cmapCodeValue(low) > cmapCodeValue(high)
            : low.some((byte, position) => byte > high[position]!);
          if (low.length !== high.length || invalidRange) throw invalidCMap();
          codespaces.push({ low, high });
        } else rules.push(readRule(next, op === 'beginbfrange'));
      }
      const end = next();
      if (end.kind !== 'operator' || end.value !== blockEnds[op]) throw invalidCMap();
    } else if (op === 'endcodespacerange' || unicode && (op === 'endbfchar' || op === 'endbfrange')) {
      throw invalidCMap();
    }
    systemInfoBeforeDictionary = token.kind === 'dictionary' && previous?.kind === 'name' && previous.value === 'CIDSystemInfo';
    previous = token;
  }
  if (!seenCMap || inCMap || !codespaces.length) return;
  return { codespaces, rules, ordering };
}

export function parsePdfCMap(declaration: PdfCMapDeclaration | undefined, unicode: boolean): CMap | undefined {
  if (!declaration || !('stream' in declaration) || declaration.useCMap !== undefined || declaration.stream.length > PDF_CMAP_MAX_BYTES) return;
  try {
    return readCMap(declaration.stream, unicode);
  } catch (error) {
    if (error instanceof PdfSourceSyntaxError) return undefined;
    throw error;
  }
}
