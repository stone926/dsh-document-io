import type { DocTextPieces } from './doc-binary-pieces.js';
import type { DocBinaryConfig, OriginalDocSource } from './doc-binary-source.js';
import { binaryProperties, CHARACTER_STYLE, characterSignature, simplePieceProperties, textStyle } from './doc-binary-properties.js';
import { DocFieldError, DocFieldStructures, docFibFlags, docUpperBound, readDocPlc, visibilityError,
  type DocPrl } from './doc-fields-structures.js';
import { DocFkp, type DocFkpKind } from './doc-styles-fkp.js';
import { DocStylesheet, type DocStyle } from './doc-styles-sheet.js';
import { DocumentError } from '../errors.js';

export type Style = Record<string, unknown>;
export interface DocFormatRun {
  istd?: number;
  properties: DocPrl[];
  signature?: string;
  piece: number;
  start: number;
  end: number;
  offset?: number;
}
export interface ParagraphFormat {
  istd: number;
  depth: number;
  cell: boolean;
  row: boolean;
  header: boolean;
  outlineLvl?: number;
  ilfo?: number;
  ilvl?: number;
  properties: DocPrl[];
  character: Style;
  offset?: number;
}

export class BinaryFormatting {
  readonly structures: DocFieldStructures;
  readonly issues = new Map<string, { message: string; cp?: number; count: number }>();
  private readonly pages;
  private readonly bte;
  private readonly pieces;
  private readonly stylesheet;
  private readonly data;
  private readonly prcs: { bytes: Buffer; offset: number; properties?: DocPrl[] }[] = [];
  private readonly last: Partial<Record<DocFkpKind, DocFormatRun>> = {};
  private readonly inherited = new Map<number, { character: Style; paragraph: DocPrl[] }>();
  private work: number;

  constructor(source: OriginalDocSource, parsed: DocTextPieces, config: DocBinaryConfig) {
    const { document, table, file } = source;
    this.work = config.maxWordFieldVisibilityWork ?? Math.max(1_000_000, 32 * parsed.totalChars);
    this.structures = new DocFieldStructures(document, table, { ...parsed, mainChars: parsed.totalChars },
      visibilityError, docFibFlags(document, visibilityError));
    this.data = file.stream('Data');
    this.pages = new DocFkp(document, config, 'reading');
    this.pieces = this.structures.pieceProperties((bytes, offset) => {
      if (this.prcs.length >= (config.maxWordFieldPrcRecords ?? 100_000)) {
        throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word property modifiers exceed the record budget.');
      }
      this.prcs.push({ bytes, offset });
    });
    const bte = (id: number) => this.attempt(() => {
      const [bytes] = this.structures.pair(id);
      return bytes.length ? readDocPlc(bytes, 4, config.maxWordFieldVisibilityBteRecords ?? 200_000, visibilityError) : undefined;
    });
    this.bte = { chpx: bte(12), papx: bte(13) };
    this.stylesheet = this.attempt(() => {
      if (!this.structures.pair(1)[0].length) return;
      return new DocStylesheet(this.structures, config, this.tick,
        (raw, offset) => binaryProperties(raw, offset, this.tick));
    });
  }

  private readonly tick = () => {
    if (--this.work < 0) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word formatting exceeds the property budget.');
  };

  private attempt<T>(fn: () => T, cp?: number): T | undefined {
    try { return fn(); }
    catch (error) {
      if (!(error instanceof DocFieldError)) throw error;
      const issue = this.issues.get(error.code);
      if (issue) issue.count++;
      else this.issues.set(error.code, { message: error.message, cp, count: 1 });
    }
  }

  private modifiers(piece: number): DocPrl[] {
    const prm = this.pieces.prms[piece]!;
    if (!(prm & 1)) return simplePieceProperties(prm, this.pieces.prmOffset + piece * 8);
    const prc = this.prcs[prm >> 1];
    if (!prc) throw visibilityError('PRM_INVALID', 'Word text modifier points outside the CLX.');
    return prc.properties ??= binaryProperties(prc.bytes, prc.offset, this.tick);
  }

  private run(kind: DocFkpKind, cp: number, fc: number, width: number, piece: number): DocFormatRun {
    const previous = this.last[kind];
    if (previous?.piece === piece && fc >= previous.start && fc + width <= previous.end) return previous;
    this.tick();
    const bte = this.bte[kind];
    const result: DocFormatRun = { start: fc, end: fc + width, piece, properties: [] };
    if (bte) this.attempt(() => {
      const [offsets, numbers] = bte;
      const index = docUpperBound(offsets, fc) - 1;
      if (index < 0 || index >= numbers.length || fc + width > offsets[index + 1]!) {
        throw visibilityError('BTE_INVALID', 'Word text is outside the formatting index.');
      }
      const page = numbers[index]!.readUInt32LE() & 0x3fffff;
      const { data, offset, fcRange } = this.pages.format(kind, page, cp, fc, width);
      result.start = Math.max(offsets[index]!, fcRange[0]);
      result.end = Math.min(offsets[index + 1]!, fcRange[1]);
      if (!data.length) return;
      result.offset = offset;
      const para = kind === 'papx';
      if (para) {
        if (data.length < 2) throw visibilityError('PAPX_INVALID', 'Incomplete Word paragraph property header.');
        result.istd = data.readUInt16LE();
      }
      result.properties = binaryProperties(para ? data.subarray(2) : data, offset + (para ? 2 : 0), this.tick,
        para ? this.data : undefined);
    }, cp);
    else result.end = Number.MAX_SAFE_INTEGER;
    if (this.pieces.prms[piece]) result.properties.push(...this.attempt(() => this.modifiers(piece), cp) ?? []);
    if (kind === 'chpx') result.signature = characterSignature(result.properties);
    this.last[kind] = result;
    return result;
  }

  private styles(index: number, kind: 1 | 2): DocStyle[] {
    if (!this.stylesheet) return [];
    return this.attempt(() => this.stylesheet!.chain(index, kind)) ?? [];
  }

  private defaults(istd: number) {
    const previous = this.inherited.get(istd);
    if (previous) return previous;
    const paragraph: DocPrl[] = [];
    let character: Style = {};
    for (const style of this.styles(istd, 1).slice().reverse()) {
      paragraph.push(...style.paragraphProperties);
      character = textStyle(character, style.characterProperties);
    }
    const result = { character, paragraph };
    this.inherited.set(istd, result);
    return result;
  }

  paragraph(cp: number, code: number): ParagraphFormat {
    const { fc, piece, index } = this.structures.piece(cp);
    const raw = this.run('papx', cp, fc, piece.width, index);
    const istd = raw.istd ?? 0, base = this.defaults(istd);
    const properties = [...base.paragraph, ...raw.properties];
    const result: ParagraphFormat = { istd, properties, character: base.character, offset: raw.offset,
      depth: 0, header: false, row: false, cell: false };
    for (const { opcode, value } of properties) {
      switch (Number(opcode)) {
        case 0x2416: result.depth = value === 1 ? Math.max(1, result.depth) : 0; break;
        case 0x6649: result.depth = value; break;
        case 0x2417: case 0x244c: result.row = value === 1; break;
        case 0x244b: result.cell = value === 1; break;
        case 0x3404: result.header = value === 1; break;
        case 0x2640: result.outlineLvl = value; break;
        case 0x460b: result.ilfo = value; break;
        case 0x260a: result.ilvl = value; break;
      }
    }
    if (istd >= 1 && istd <= 9) result.outlineLvl = istd - 1;
    if (code === 7 && !result.row) result.cell = true;
    return result;
  }

  character(cp: number, fc: number, width: number, piece: number) {
    return this.run('chpx', cp, fc, width, piece);
  }

  text(run: DocFormatRun, base: Style): Style {
    let style = base;
    for (const prop of run.properties) if (Number(prop.opcode) === CHARACTER_STYLE) {
      // Some legacy DOC writers place a paragraph style index in sprmCIstd; Word ignores non-character styles there.
      if (this.stylesheet && this.attempt(() => this.stylesheet!.styleKind(prop.value)) === 1) continue;
      for (const item of this.styles(prop.value, 2).slice().reverse()) style = textStyle(style, item.characterProperties);
    }
    return textStyle(style, run.properties);
  }
}
