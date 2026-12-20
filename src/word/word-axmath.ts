import { mathGap, type MathGap } from '../office/office-math-gaps.js';
import { latexText, mathFence, normalizeLatex, scriptBase } from '../office/office-math-latex.js';
import { EquationError, EquationReader, equationHash, equationRange } from './word-equation-stream.js';
import type { DecodedEquation, EquationFacts, EquationRange } from './word-equation-stream.js';

const slots = new Map([[0x80, 2], [0x88, 1], [0xad, 1], [0xae, 1], [0xaf, 2], [0xbf, 2], [0x151, 1], [0x155, 1]]);
const symbols = new Map([[0x412, '+'], [0x413, '-'], [0x414, '\\cdot{}'], [0x415, '\\times{}'], [0x419, '='], [0x41d, '\\approx{}'], [0x428, '\\ll{}']]);
const hex = (n: number) => '0x' + n.toString(16);
const utf16 = new TextDecoder('utf-16le', { fatal: true, ignoreBOM: true });
type Node = { kind: number; start: number; glyph: number; color: number; style: number; flags: number; rows?: Node[][] } | { label: MathGap };

class AxReader extends EquationReader {
  count = 0;
  ranges: EquationRange[] = [];
  metadata: EquationFacts = {};
  constructor(data: Buffer) { super(data, 'AxMath Contents', 'AXMATH_INVALID_DATA'); }
  cstring() {
    const offset = this.pos;
    if (this.take(3).toString('hex') !== 'fffeff') throw new EquationError('AXMATH_ENCODING_UNSUPPORTED', 'Unsupported AxMath CString encoding', offset);
    let count = this.u8();
    if (count === 255) { count = this.u16(); if (count === 65535) count = this.u32(); }
    if (count > 32768) throw new EquationError('AXMATH_BUDGET_EXCEEDED', 'AxMath CString exceeds the character budget', offset);
    const bytes = this.take(count * 2);
    try { return { value: utf16.decode(bytes), offset, byteLength: this.pos - offset }; }
    catch (error) {
      if (!(error instanceof TypeError)) throw error;
      throw new EquationError('AXMATH_INVALID_DATA', 'Invalid Unicode AxMath CString', offset);
    }
  }
  sequence(depth: number): Node[] {
    const nodes: Node[] = [];
    while (this.failureStart === undefined) {
      const start = this.pos;
      try {
        if (depth > 96 || this.count >= 50000) throw new EquationError('AXMATH_BUDGET_EXCEEDED', 'AxMath record/nesting budget exceeded', start);
        const tag = this.u8();
        if (tag === 0) break;
        if (tag !== 1) throw new EquationError('AXMATH_RECORD_UNSUPPORTED', 'Unknown AxMath sequence marker ' + hex(tag), start);
        const header = this.take(19), kind = header.readUInt32LE(0), count = header.readUInt32LE(15);
        const node: Node = { kind, start, style: header[4]!, glyph: header.readUInt16LE(5), color: header.readUInt32LE(7), flags: header.readUInt32LE(11) };
        this.counted(kind); this.count++;
        if (kind === 1 || kind === 2 || kind === 0x65 || kind >= 0x400) {
          if (count) throw new EquationError('AXMATH_INVALID_DATA', 'AxMath leaf record has a nonzero child count', start);
        } else if (kind === 6 || kind === 7) {
          if (count > 100000) throw new EquationError('AXMATH_BUDGET_EXCEEDED', 'AxMath outline exceeds the point budget', start);
          this.take(count * 9);
          const shapeStart = this.pos, shape = this.take(38);
          node.glyph = shape.readUInt16LE(32);
          if (Array.from({ length: 8 }, (_, i) => shape.readFloatLE(i * 4)).some(n => !Number.isFinite(n))) this.warn('AXMATH_OUTLINE_METADATA', 'Non-finite outline metadata', shapeStart);
          if (shape.readUInt32LE(34)) this.warn('AXMATH_OUTLINE_METADATA', 'Unrecognized outline metadata flags', shapeStart + 34);
        } else if (kind >= 0x80 && kind < 0x400) {
          if (count > 128) throw new EquationError('AXMATH_BUDGET_EXCEEDED', 'AxMath template exceeds the slot budget', start);
          if (slots.has(kind) && slots.get(kind) !== count) throw new EquationError('AXMATH_TEMPLATE_UNSUPPORTED', `AxMath template ${hex(kind)} has an unsupported slot count ${count}`, start);
          node.rows = [];
          for (let i = 0; i < count && this.failureStart === undefined; i++) {
            const rowStart = this.pos;
            try { if (this.take(19).some(Boolean)) this.warn('AXMATH_ROW_METADATA', 'Unrecognized AxMath row metadata', rowStart); }
            catch (error) { node.rows.push([{ label: this.failure(error, rowStart) }]); break; }
            node.rows.push(this.sequence(depth + 1));
          }
        } else {
          const next = this.data[this.pos];
          if (count || next !== 0 && next !== 1) throw new EquationError('AXMATH_RECORD_UNSUPPORTED', 'Unsupported AxMath record ' + hex(kind), start);
          this.ranges.push({ ...equationRange(this.data, start, this.pos - start), recordStatus: 'skipped-record' });
          this.warn('AXMATH_RECORD_UNSUPPORTED', `Unsupported AxMath record ${hex(kind)}; its header was skipped and decoding continued.`, start,
            { recordStatus: 'skipped-record', recordKind: kind });
          nodes.push({ label: 'unreadable part' });
          continue;
        }
        nodes.push(node);
      } catch (error) { nodes.push({ label: this.failure(error, start) }); }
    }
    return nodes;
  }
  latex(nodes: Node[]): string {
    const pieces: string[] = [];
    for (const node of nodes) {
      if ('label' in node) { pieces.push(mathGap(node.label)); continue; }
      const { kind, glyph, start } = node;
      const unknown = (label: string, gap: MathGap = 'unreadable part') => {
        this.warn('AXMATH_LATEX_PARTIAL', label, start);
        return mathGap(gap);
      };
      let extra = node.style || node.flags ? unknown('AxMath unrecognized node style/flags', 'unknown format') : '';
      let value: string;
      if ([1, 2, 6, 7].includes(kind)) {
        const scalar = String.fromCharCode(glyph);
        const unresolvedCharacter = () => {
          const code = 'U+' + glyph.toString(16).toUpperCase().padStart(4, '0');
          this.warn('AXMATH_LATEX_PARTIAL', 'AxMath unresolved character ' + code, start);
          return '\\text{[' + code + ']}';
        };
        value = /[\p{Cc}\p{Cs}\p{Co}]/u.test(scalar)
          ? unresolvedCharacter()
          : latexText(scalar, { upright: kind === 1 && /^[A-Za-z]$/.test(scalar) });
      } else if (kind === 0x65) value = glyph || node.color || node.flags || node.style ? unknown('AxMath spacing variant', 'unknown spacing') : '\\,';
      else if (kind >= 0x400) {
        value = symbols.get(kind) ?? unknown('AxMath symbol ' + hex(kind), 'unknown symbol');
        if (glyph) value += unknown('AxMath symbol with unexpected character data');
      } else {
        const rows = node.rows!.map(row => this.latex(row));
        while (rows.length < (slots.get(kind) ?? 0)) rows.push(unknown('AxMath missing template slot',
          kind === 0x80 ? rows.length === 0 ? 'missing numerator' : 'missing denominator'
            : kind === 0xae || rows.length === 1 ? 'missing subscript'
              : [0xad, 0xaf, 0xbf].includes(kind) ? 'missing superscript' : 'missing term'));
        if (glyph) extra += unknown('AxMath template with unexpected character data');
        switch (kind) {
          case 0x80: value = `\\frac{${rows[0]}}{${rows[1]}}`; break;
          case 0x88: value = `\\sqrt{${rows[0]}}`; break;
          case 0xad: case 0xae: case 0xaf:
            value = pieces.length ? scriptBase(pieces.pop()!) : unknown('AxMath script has no preceding base', 'missing base');
            if (kind !== 0xae) value += `^{${rows[0]}}`;
            if (kind !== 0xad) value += `_{${rows[kind === 0xae ? 0 : 1]}}`;
            break;
          case 0xbf: value = `{}^{${rows[0]}}_{${rows[1]}}`; break;
          case 0x151: case 0x155: value = mathFence(kind === 0x151 ? '(' : '|', rows[0]!, kind === 0x151 ? ')' : '|'); break;
          default: value = unknown('AxMath template ' + hex(kind), 'unknown layout') + '{' + rows.join(' ; ') + '}';
        }
      }
      pieces.push(value + extra);
    }
    return pieces.join('');
  }
}

export function parseAxmathContents(data: Buffer): DecodedEquation {
  if (data.length > 1_000_000) throw new EquationError('AXMATH_BUDGET_EXCEEDED', 'AxMath Contents exceeds the 1 MB budget');
  const r = new AxReader(data);
  let nodes: Node[] = [], dimensions: number[] | null = null, headerBytes: number | null = null;
  try {
    const fonts = r.cstring(), fontPreset = r.cstring(), offset = r.pos, settings = r.take(392);
    Object.assign(r.metadata, { fonts, fontPreset, settings: { offset, byteLength: settings.length, sha256: equationHash(settings) } });
    const rootStart = r.pos, root = r.take(23);
    r.metadata.root = { offset: rootStart, byteLength: root.length, hex: root.toString('hex') };
    if (root[0] !== 1 || root.subarray(1).some(Boolean)) throw new EquationError('AXMATH_LAYOUT_UNSUPPORTED', 'Unsupported AxMath root/settings layout', rootStart);
    headerBytes = r.pos;
    nodes = r.sequence(0);
    if (r.failureStart === undefined) {
      const end = r.pos;
      if (r.u8() !== 0) throw new EquationError('AXMATH_INVALID_DATA', 'Unsupported AxMath root terminator', end);
      const floats = r.take(8);
      dimensions = [floats.readFloatLE(0), floats.readFloatLE(4)];
      if (!dimensions.every(x => Number.isFinite(x) && x >= 0)) {
        dimensions = null;
        throw new EquationError('AXMATH_INVALID_DATA', 'Invalid AxMath stored dimensions', r.pos - 8);
      }
    }
  } catch (error) {
    if (!(error instanceof EquationError)) throw error;
    nodes.push({ label: r.failure(error, error.offset) });
  }
  if (r.failureStart === undefined && r.pos !== data.length) {
    r.warn('AXMATH_TRAILING_DATA', 'Uninterpreted bytes after AxMath dimensions', r.pos);
    r.failureStart = r.pos;
    nodes.push({ label: 'unreadable tail' });
  }
  let text = r.latex(nodes);
  if (!text.trim()) { r.warn('AXMATH_EMPTY_OUTPUT', 'AxMath contains no decoded mathematical content', r.pos); text = mathGap('empty formula'); }
  if (r.failureStart !== undefined) r.ranges.push(equationRange(data, r.failureStart));
  const readable = normalizeLatex(text), partial = r.diagnostics.length > 0;
  return { text: readable.text, diagnostics: r.diagnostics, sourceCoverage: partial ? 'partial' : 'accounted',
    provenance: { backend: 'axmath-static-latex', format: 'AxMath Contents observed CArchive grammar',
      readability: readable.provenance, bytes: data.length, sha256: equationHash(data), consumedBytes: r.pos, headerBytes, records: r.records, metadata: r.metadata,
      storedDimensions: dimensions, mathematicalContent: partial ? 'partial' : 'decoded', sourceFullyParsed: r.pos === data.length && r.failureStart === undefined,
      uninterpretedRanges: r.ranges, fallbackRequired: partial, mathematicalEquivalence: 'not-independently-verified',
      layoutNotes: ['The private grammar is limited to the observed settings/root serialization and supported record families.',
        'Fonts, colors, precise spacing, outline geometry and exact placement are not reconstructed.'] } };
}
