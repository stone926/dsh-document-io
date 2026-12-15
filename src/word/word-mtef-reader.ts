import { currentRecoveryMode, recoveryAssessment, type RecoveryAssessment } from '../recovery-policy.js';
import { canonicalSymbolFont, decodeSymbol } from '../font/symbol-maps.js';
import { EquationError, EquationReader, equationRange } from './word-equation-stream.js';
import type { EquationFacts, EquationRange } from './word-equation-stream.js';

export type MtefNode = { tag: 'unknown'; text: string } | { tag: 'line' | 'pile'; children: Node[] }
  | { tag: 'char'; code: number | null; face: number; fontPosition: number | null; functionStart?: boolean;
    fontCharacter?: string; legacySpace?: 'small' | 'medium'; embellishments: Node[] }
  | { tag: 'template'; selector: number; variation: number; options: number; children: Node[] }
  | { tag: 'cases'; rows: [Node, Node][] }
  | { tag: 'matrix'; rows: number; columns: number; children: Node[] }
  | { tag: 'embellishment'; value: number };
export type Node = MtefNode & { start?: number; end?: number };

const hex = (n: number) => '0x' + n.toString(16);
function legacyTemplate(selector: number, variation: number): [number, number] | undefined {
  if (selector <= 5 && variation < 3) return [selector, [3, 1, 2][variation]!];
  if ((selector === 6 || selector === 7) && !variation) return [selector, 3];
  if (selector === 13 && variation < 2) return [10, variation];
  if (selector === 14 && variation < 2) return [11, 0];
  if ((selector === 15 || selector === 44) && variation < 3) return [[28, 27, 29][variation]!, Number(selector === 44)];
  if ((selector === 16 || selector === 17) && variation < 2) return [selector - 4, variation];
  if (selector >= 18 && selector <= 20 && variation < 2) return [14, ((selector - 17) << 4) | (variation ? 8 : 4)];
  if ((selector === 29 || selector === 35) && variation < 3) return [selector === 29 ? 16 : 19, [0x50, 0x70, 0x40][variation]!];
  if (selector === 41 && !variation) return [11, 1];
  if (selector === 42 && !variation) return [21, 0x20];
  if (selector === 39 && variation < 3) return [23, [0x20, 0x10, 0x30][variation]!];
  if ((selector === 46 || selector === 47) && variation < 3) return [31, variation + 1 | (selector === 46 ? 4 : 0)];
  return undefined;
}

export class MtefReader extends EquationReader {
  version = 5;
  count = 0;
  readonly fonts: Record<number, { name: string; style?: number; legacy?: boolean; encoding?: number }> = {};
  readonly styles: Record<number, number[]> = {};
  readonly ranges: EquationRange[] = [];
  readonly layoutNotes: string[] = [];
  readonly sourceFunctions: EquationFacts[] = [];
  readonly sourceSpacing: EquationFacts[] = [];
  readonly characterMappings: EquationFacts[] = [];
  readonly encodings: Record<number, string> = { 1: 'MTCode', 2: 'Unknown', 3: 'Symbol', 4: 'MTExtra' };
  private readonly preferredFonts: Record<number, number> = {};
  private fontCount = 0;
  private styleCount = 0;
  private encodingCount = 4;
  constructor(data: Buffer, private readonly sourceLayer: RecoveryAssessment['sourceLayer'] = 'original') {
    super(data, 'MTEF', 'MTEF_INVALID_DATA');
  }

  private uint(): number { const byte = this.u8(); return byte === 255 ? this.u16() : byte; }
  private sint(): number { const byte = this.u8(); return byte === 255 ? this.u16() - 32768 : byte - 128; }
  zstring(): string {
    const size = this.data.subarray(this.pos, this.pos + 4097).indexOf(0);
    if (size < 0) throw new EquationError('MTEF_INVALID_DATA', 'Unterminated MTEF string', this.pos);
    return this.take(size + 1).toString('latin1', 0, size);
  }
  private dimensions() {
    let remaining = this.u8();
    while (remaining > 0) {
      const n = this.u8();
      if (n >> 4 === 15) remaining--;
      if ((n & 15) === 15) remaining--;
    }
  }
  private ruler() { this.take(this.u8() * 3); }

  private fontCharacter(face: number, position: number, start: number): string | undefined {
    const fontIndex = face < 0 ? -face : this.preferredFonts[face];
    const font = fontIndex === undefined ? undefined : this.fonts[fontIndex];
    const canonical = canonicalSymbolFont(font?.name);
    const encoding = font?.encoding === undefined ? undefined : this.encodings[font.encoding];
    if (!font || !canonical || !(position >= 0x20 && position <= 0xff || font.legacy && position >= 0xf000 && position <= 0xf0ff)) return;
    const conventional = font.legacy || canonicalSymbolFont(encoding) === canonical;
    const heuristic = !conventional && encoding === 'Unknown' && currentRecoveryMode() === 'heuristic';
    if (!conventional && !heuristic) return;
    const [text, evidence] = decodeSymbol(font.name, position.toString(16));
    if (text === undefined) return;
    const recovery = recoveryAssessment({ sourceLayer: this.sourceLayer,
      derivation: heuristic ? 'heuristic' : 'conventional-mapping', evidenceStatus: 'supported', decision: 'accept' });
    this.characterMappings.push({ ...evidence, offset: start, typeface: face, fontIndex, fontPosition: position, encoding,
      recovery });
    return text;
  }

  sequence(depth = 0): Node[] {
    const result: Node[] = [];
    while (this.failureStart === undefined) {
      const start = this.pos;
      try {
        if (depth > 96 || this.count > 50000) throw new EquationError('MTEF_BUDGET_EXCEEDED', 'MTEF nesting/record budget exceeded', start);
        const tag = this.u8();
        if (!tag) break;
        this.count++;
        const node = this.record(tag, start, depth, result.at(-1));
        this.counted(tag);
        if (node?.tag === 'cases') {
          const brace = result.pop()!;
          this.layoutNotes.push('Legacy two-row brace and adjoining upper/lower conditions at offsets ' + brace.start + ' and ' + start + ' form a cases layout.');
          result.push({ ...node, start: brace.start, end: this.pos });
        } else if (node) result.push({ ...node, start, end: this.pos });
      } catch (error) { result.push({ tag: 'unknown', text: this.failure(error, start), start, end: this.pos }); }
    }
    return result;
  }

  private record(raw: number, start: number, depth: number, previous?: Node): MtefNode | undefined {
    const old = this.version === 3, tag = old ? raw & 15 : raw;
    let flags = old ? raw >> 4 : 0;
    if (tag >= 100) {
      const size = this.uint(), payloadOffset = this.pos;
      this.take(size);
      const next = this.data[this.pos];
      if (next === undefined || next > 19 && next < 100) throw new EquationError('MTEF_UNKNOWN_RECORD_BOUNDARY', `MTEF record ${tag} payload is not followed by a record tag`, start);
      this.ranges.push({ ...equationRange(this.data, payloadOffset, size), recordStatus: 'skipped-record', recordTag: tag });
      this.warn('MTEF_UNKNOWN_RECORD', `Uninterpreted future record ${tag} (${size} bytes); its declared length was skipped and decoding continued.`, start,
        { recordStatus: 'skipped-record', recordTag: tag, payloadOffset, payloadByteLength: size });
      return { tag: 'unknown', text: 'MTEF record ' + tag };
    }
    if (old && flags && tag >= 7 && tag <= 14) {
      const name = tag >= 10 ? 'typesize' : ['ruler', 'font', 'size'][tag - 7];
      throw new EquationError('MTEF_UNKNOWN_RECORD', 'Legacy ' + name + ' record has unknown option flags', start);
    }
    if (tag >= 10 && tag < 15) return;
    switch (tag) {
      case 7: this.ruler(); return;
      case 8:
        if (old) {
          const face = this.u8(), style = this.u8();
          this.fonts[face] = { name: this.zstring(), style, legacy: true };
        } else this.styles[++this.styleCount] = [this.uint(), this.u8()];
        return;
      case 9: { const size = this.u8(); this.take(size === 101 ? 2 : size === 100 ? 3 : 1); return; }
    }
    if (!old && tag >= 15 && tag <= 19) {
      switch (tag) {
        case 15: this.uint(); break;
        case 16: { const options = this.u8(); this.take(options & 1 ? 8 : 6); if (options & 4) this.zstring(); break; }
        case 17: this.fonts[++this.fontCount] = { encoding: this.uint(), name: this.zstring() }; break;
        case 18:
          this.u8(); this.dimensions(); this.dimensions();
          for (let face = 1, count = this.u8(); face <= count; face++) {
            const index = this.uint();
            delete this.preferredFonts[face];
            if (index) {
              this.u8();
              if (this.fonts[index]) this.preferredFonts[face] = index;
            }
          }
          break;
        case 19: this.encodings[++this.encodingCount] = this.zstring(); break;
      }
      return;
    }
    if (tag < 1 || tag > 6) throw new EquationError('MTEF_UNKNOWN_RECORD', `Unknown ${old ? 'legacy ' : ''}MTEF record ${tag}; remaining bytes retained in the original stream`, start);
    if (!old) flags = this.u8();
    const allowed = [0, 15, old ? 11 : 63, 8, 10, 8, 8][tag]!;
    if (flags & ~allowed) throw new EquationError('MTEF_UNKNOWN_RECORD', `Unknown flags ${hex(flags)} on ${old ? 'legacy ' : ''}MTEF record ${tag}`, start);
    if (flags & 8) { const x = this.u8(), y = this.u8(); if (x === 128 && y === 128) this.take(4); }
    const sub = () => this.sequence(depth + 1);
    const ruler = () => { if (flags & 2) { this.ruler(); if (old) this.counted(7); } };
    switch (tag) {
      case 1:
        if (flags & 4) this.take(2);
        ruler();
        return { tag: 'line', children: flags & 1 ? [] : sub() };
      case 2: {
        if (old) {
          const face = this.u8() - 128, glyph = this.u16(), font = face < 0 ? this.fonts[-face]?.name ?? null : null;
          const unknown = face < 0 && !(font?.toLowerCase() === 'times new roman' && glyph === 45)
            || face === 11 && ![0x22ef, 0x2218, 0x2229, 0x222a].includes(glyph)
            || glyph < 256 && (face === 4 || face === 5 || face === 6 && /\p{L}/u.test(String.fromCharCode(glyph)));
          const fontCharacter = unknown ? this.fontCharacter(face, glyph, start) : undefined;
          if (unknown && fontCharacter === undefined) this.warn('MTEF_CHAR_ENCODING', `Legacy character ${glyph} uses an unresolved symbolic font position`, start, { typeface: face, fontName: font });
          let legacySpace: 'small' | 'medium' | undefined;
          if (face === 24 && glyph === 0xeb04) legacySpace = 'medium';
          if (face === 24 && glyph === 0xeb02 && !flags) legacySpace = 'small';
          return { tag: 'char', face, code: unknown ? null : glyph, fontPosition: unknown ? glyph : null,
            fontCharacter, legacySpace, embellishments: flags & 2 ? sub() : [] };
        }
        const face = this.sint(), code = flags & 32 ? null : this.u16();
        const bytePosition = flags & 4 ? this.u8() : null, wordPosition = flags & 16 ? this.u16() : null;
        const ambiguousPosition = bytePosition !== null && wordPosition !== null;
        if (ambiguousPosition) this.warn('MTEF_CHAR_ENCODING', 'Both 8- and 16-bit font positions are present', start, { bytePosition, wordPosition });
        const fontPosition = ambiguousPosition ? null : bytePosition ?? wordPosition;
        const fontCharacter = code === null && fontPosition !== null ? this.fontCharacter(face, fontPosition, start) : undefined;
        return { tag: 'char', face, code, fontPosition, fontCharacter, functionStart: !!(flags & 2), embellishments: flags & 1 ? sub() : [] };
      }
      case 3: {
        const selector = this.u8();
        let variation = this.u8();
        if (!old && variation & 128) variation = (variation & 127) | this.u8() << 8;
        const options = this.u8(), children = sub();
        if (old && raw === 3 && selector === 42 && variation === 2 && !options && previous?.end === start) {
          const pair = this.legacyCases(previous, children);
          if (pair) return pair;
        }
        return old ? this.legacyTemplate(selector, variation, options, children, start) : { tag: 'template', selector, variation, options, children };
      }
      case 4: this.take(2); ruler(); return { tag: 'pile', children: sub() };
      case 5: {
        this.take(3);
        const rows = this.u8(), columns = this.u8();
        const rowFlags = this.take(Math.floor((rows + 4) / 4)), colFlags = this.take(Math.floor((columns + 4) / 4));
        if (rowFlags.some(Boolean) || colFlags.some(Boolean)) this.warn('MTEF_MATRIX_PARTITIONS', (old ? 'Legacy matrix' : 'Matrix') + ' partition lines are retained in evidence but not reproduced in LaTeX', start);
        return { tag: 'matrix', rows, columns, children: sub() };
      }
      default: return { tag: 'embellishment', value: this.u8() };
    }
  }

  // Equation Editor places a right-hand pair of limits after a left brace.
  // Require the two adjacent, unshifted templates, an explicit brace glyph,
  // and exactly two populated lines on each side before pairing their rows.
  private legacyCases(left: Node, slots: Node[]): MtefNode | undefined {
    if (left.tag !== 'template' || left.selector !== 2 || left.variation !== 1 || left.options ||
      left.start === undefined || this.data[left.start] !== 3 || left.children.length !== 2 || slots.length !== 4) return;
    const [pile, brace] = left.children;
    if (brace?.tag !== 'char' || brace.face !== 22 || brace.code !== 0x7b || brace.embellishments.length ||
      pile?.tag !== 'pile' || pile.children.length !== 2 || pile.start === undefined || this.data[pile.start] !== 4) return;
    const [main, lower, upper, operator] = slots;
    if (main?.tag !== 'line' || main.children.length || operator?.tag !== 'line' || operator.children.length) return;
    const [first, second] = pile.children;
    if (![first, second, lower, upper].every(line => line?.tag === 'line' && line.children.length &&
      line.start !== undefined && this.data[line.start] === 1)) return;
    return { tag: 'cases', rows: [[first!, upper!], [second!, lower!]] };
  }

  private legacyTemplate(selector: number, variation: number, options: number, children: Node[], start: number): MtefNode {
    let canonical = legacyTemplate(selector, variation);
    if (canonical && selector >= 18 && selector <= 20) {
      const glyph = children[1], empty: Node = { tag: 'line', children: [] };
      if (glyph?.tag !== 'char' || glyph.code !== [0x2190, 0x2192, 0x2194][selector - 18]) canonical = undefined;
      else children.splice(variation ? 0 : 1, 0, empty);
    }
    if (canonical && (selector === 29 || selector === 35)) {
      const glyph = children[3], lower = children[1], upper = children[2];
      if (children.length !== 4 || children[0]?.tag !== 'line' || lower?.tag !== 'line' || upper?.tag !== 'line' ||
        glyph?.tag !== 'char' || glyph.code !== (selector === 29 ? 0x2211 : 0x222a) || variation !== 1 && upper.children.length ||
        variation === 2 && lower.children.length) canonical = undefined;
    }
    if (canonical && selector === 42) {
      let glyph = children[3];
      if (glyph?.tag === 'line' && glyph.children.length === 1) glyph = glyph.children[0];
      if (glyph?.tag !== 'char') canonical = undefined;
    }
    if (!canonical) {
      canonical = [100 + selector, variation];
      this.warn('MTEF_LEGACY_TEMPLATE_UNSUPPORTED', `Legacy template ${selector} variation ${variation} retains its source children`, start, { selector, variation });
    } else if (selector === 41) this.layoutNotes.push('Legacy diagonal fraction geometry is represented as a mathematical fraction.');
    return { tag: 'template', selector: canonical[0], variation: canonical[1], options, children };
  }
}
