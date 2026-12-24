import { docU16, needDocRange, visibilityError } from './doc-fields-structures.js';
import type { DocFieldStructures, DocPrl } from './doc-fields-structures.js';
import type { DocFieldConfig, DocFieldPair } from './doc-fields-types.js';

export type DocPropertyKind = 'char' | 'style-char' | 'para';

export interface DocStyle {
  istd: number;
  sti: number | null;
  kind: number;
  parentIstd: number;
  revisionMarked: false;
  stream: string;
  streamOffset: number;
  byteLength: number;
  stdfHex: string;
  paragraphProperties: DocPrl[];
  characterProperties: DocPrl[];
}

const u16 = (raw: Buffer, offset: number) => docU16(raw, offset, visibilityError);
const need = (raw: Buffer, offset: number, size: number) => needDocRange(raw, offset, size, visibilityError);

export class DocStylesheet {
  readonly raw: Buffer;
  readonly meta: DocFieldPair & { cbStshi: number; count: number; baseSize: number };
  private readonly slices: { start: number; size: number }[] = [];
  private readonly styles = new Map<number, DocStyle>();
  private readonly chains = new Map<number, DocStyle[]>();

  constructor(structures: DocFieldStructures, private readonly config: DocFieldConfig,
    private readonly tick: () => void, private readonly prls: (raw: Buffer, offset: number, kind: DocPropertyKind) => DocPrl[]) {
    const [raw, meta] = structures.pair(1);
    if (raw.length > (config.maxWordFieldStyleBytes ?? 4 * 1024 ** 2)) {
      throw visibilityError('BUDGET_EXCEEDED', 'STSH bytes exceed their budget.');
    }
    const cbStshi = u16(raw, 0), count = u16(raw, 2), baseSize = u16(raw, 4);
    if (cbStshi < 18 || count < 15 || count >= 0xffe || (baseSize !== 10 && baseSize !== 18)) {
      throw visibilityError('STYLE_INVALID', 'STSH header has unsupported bounds or base size.');
    }
    if (count > (config.maxWordFieldStyles ?? 4093)) throw visibilityError('BUDGET_EXCEEDED', 'Style count exceeds its budget.');
    need(raw, 2, cbStshi);
    this.raw = raw;
    this.meta = { ...meta, cbStshi, count, baseSize };
    let cursor = 2 + cbStshi;
    for (let index = 0; index < count; index++) {
      tick();
      const size = u16(raw, cursor);
      need(raw, cursor + 2, size);
      this.slices.push({ start: cursor + 2, size });
      cursor += 2 + size;
    }
    if (cursor !== raw.length) throw visibilityError('STYLE_INVALID', 'STSH has unexplained trailing bytes.');
  }

  private read(istd: number): DocStyle {
    const slice = this.slices[istd];
    if (!slice) throw visibilityError('STYLE_INVALID', 'Style index is outside STSH.', { istd });
    const { start, size } = slice, { offset, stream, baseSize } = this.meta;
    const streamOffset = offset + start;
    if (!size && istd === 0xA) return { istd, sti: null, kind: 2, parentIstd: 0xfff, revisionMarked: false,
      stream, streamOffset, byteLength: 0, stdfHex: '', paragraphProperties: [], characterProperties: [] };
    const raw = this.raw.subarray(start, start + size);
    need(raw, 0, baseSize + 4);
    const word1 = raw.readUInt16LE(2), kind = word1 & 15, parentIstd = word1 >>> 4, cupx = raw.readUInt16LE(4) & 15;
    const revision = baseSize === 18 && Boolean(raw.readUInt16LE(10) & 0x1000);
    if (raw.readUInt16LE(6) !== size || revision || (kind !== 1 && kind !== 2) || cupx !== (kind === 1 ? 2 : 1)) {
      throw visibilityError('STYLE_UNSUPPORTED', 'Style type, revision state or UPX count is unsupported.', { istd });
    }
    const length = u16(raw, baseSize), nameEnd = baseSize + 2 + 2 * length;
    if (u16(raw, nameEnd)) throw visibilityError('STYLE_INVALID', 'Style name is not terminated.', { istd });
    let cursor = nameEnd + 2;
    const upx: { payload: Buffer; offset: number }[] = [];
    for (let index = 0; index < cupx; index++) {
      const size = u16(raw, cursor), padded = size + size % 2;
      need(raw, cursor + 2, padded);
      upx.push({ payload: raw.subarray(cursor + 2, cursor + 2 + size), offset: streamOffset + cursor + 2 });
      cursor += 2 + padded;
    }
    if (cursor !== raw.length) throw visibilityError('STYLE_INVALID', 'Style UPX boundaries are inconsistent.', { istd });
    let paragraphProperties: DocPrl[] = [];
    if (kind === 1) {
      const { payload, offset } = upx[0]!;
      if (u16(payload, 0) !== istd) throw visibilityError('STYLE_INVALID', 'Paragraph style UPX has inconsistent istd.', { istd });
      paragraphProperties = this.prls(payload.subarray(2), offset + 2, 'para');
    }
    const { payload, offset: charOffset } = upx[cupx - 1]!;
    return { istd, sti: raw.readUInt16LE(0) & 0xfff, kind, parentIstd, revisionMarked: false,
      stream, streamOffset, byteLength: size, stdfHex: raw.toString('hex', 0, baseSize), paragraphProperties,
      characterProperties: this.prls(payload, charOffset, 'style-char') };
  }

  styleKind(index: number): number | undefined {
    let value = this.styles.get(index);
    if (!value) {
      value = this.read(index);
      this.styles.set(index, value);
    }
    return value.kind;
  }

  chain(index: number, kind: 1 | 2): DocStyle[] {
    const key = index * 2 + kind - 1, cached = this.chains.get(key);
    if (cached) return cached;
    const chain: DocStyle[] = [], seen = new Set<number>();
    while (index !== 0xfff) {
      this.tick();
      if (seen.has(index) || chain.length >= (this.config.maxWordFieldStyleDepth ?? 64)) {
        throw visibilityError('STYLE_INVALID', 'Style inheritance cycles or exceeds its depth budget.', { istd: index });
      }
      seen.add(index);
      let value = this.styles.get(index);
      if (!value) {
        value = this.read(index);
        this.styles.set(index, value);
      }
      if (value.kind !== kind) throw visibilityError('STYLE_INVALID', 'Style inheritance changes style kind.', { istd: index });
      chain.push(value);
      index = value.parentIstd;
    }
    this.chains.set(key, chain);
    return chain;
  }
}
