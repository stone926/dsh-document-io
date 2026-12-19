import { cfbBudget, cfbError, CfbProofError, hasCfbSignature, type CfbMode, type CfbSource } from './cfb-source.js';

export const CFB_HEADER_BYTES = 512;
const CFB_MINI_SHIFT = 6;
export const CFB_MINI_SIZE = 1 << CFB_MINI_SHIFT;
export const CFB_FREE = 0xffffffff;
export const CFB_END = 0xfffffffe;
export const FAT_SECTOR = 0xfffffffd;
export const DIFAT_SECTOR = 0xfffffffc;
export const HEADER_FAT_SLOTS = 109;

export interface CfbProofLimits {
  maxSectors?: number;
  maxChainSectors?: number;
  maxDirectoryDepth?: number;
  maxPathCharacters?: number;
}

export class CfbAllocation {
  readonly header: Buffer;
  readonly sectorSize: number;
  readonly sectorCount: number;
  readonly remainder: number;
  readonly major: number;
  readonly cutoff: number;
  readonly fatIds: number[] = [];
  readonly difatIds: number[] = [];
  private readonly owners: Uint8Array;
  private readonly fat: Uint32Array;
  private partialClaimed = false;
  readonly warnings: string[] = [];

  constructor(readonly source: CfbSource, readonly mode: CfbMode, readonly proof: CfbProofLimits = {}, allowUnusedTail = false) {
    if (mode === 'append-proof' && (source.size < CFB_HEADER_BYTES || source.size % CFB_HEADER_BYTES)) {
      throw new CfbProofError('DOC_BOOKMARK_CFB_UNSUPPORTED', 'Preparation requires a complete sector-aligned CFB container.');
    }
    if (source.size < CFB_HEADER_BYTES) this.fail('CFB header is truncated.');
    this.header = source.read(0, CFB_HEADER_BYTES);
    if (mode === 'append-proof' && !hasCfbSignature(this.header)) {
      throw new CfbProofError('DOC_BOOKMARK_CFB_UNSUPPORTED', 'Preparation requires a complete sector-aligned CFB container.');
    }
    if (!hasCfbSignature(this.header)) this.fail('Legacy container header is unavailable or invalid.');
    this.major = this.header.readUInt16LE(26);
    const shift = this.header.readUInt16LE(30);
    if (mode === 'append-proof' && (this.major !== 3 || shift !== 9)) {
      throw new CfbProofError('DOC_BOOKMARK_CFB_UNSUPPORTED', 'Only verified CFB v3 sector and mini-stream headers are supported.');
    }
    if (mode === 'padding' && (this.major !== 3 || shift !== 9)) this.fail('Tail padding preparation supports only CFB version 3.');
    if (mode === 'streams' && ((this.major !== 3 || shift !== 9) && (this.major !== 4 || shift !== 12))) this.alignmentError();
    if (shift !== 9 && shift !== 12) this.fail('CFB sector size is invalid.');
    this.sectorSize = 1 << shift;
    this.sectorCount = Math.ceil(source.size / this.sectorSize) - 1;
    this.remainder = source.size % this.sectorSize;
    if (mode === 'streams' && (this.remainder && !allowUnusedTail || source.size < this.sectorSize)) this.alignmentError();
    this.cutoff = this.header.readUInt32LE(56);
    if (mode !== 'directory') this.checkHeader();
    if (this.sectorCount < 1) this.fail('CFB allocation table is empty.');
    if (mode === 'append-proof' && this.sectorCount > (proof.maxSectors ?? 200000)) {
      cfbBudget('CFB sector count exceeds its budget.', mode);
    }
    this.owners = new Uint8Array(this.sectorCount);
    this.fat = this.loadFat();
  }

  fail(message: string): never {
    return cfbError(message, this.mode);
  }

  recover(message: string): void {
    if (this.mode === 'append-proof') this.fail(message);
    if (this.mode === 'padding') this.fail(message);
    if (this.mode === 'streams' && this.warnings.length < 32) {
      const warning = `CFB parser recovered from a metadata defect: ${message}.`;
      if (!this.warnings.includes(warning)) this.warnings.push(warning);
    }
  }

  private alignmentError(): never {
    return cfbError('CFB sector size or file alignment is invalid.', this.mode, 'legacy-container-alignment-invalid');
  }

  private checkHeader(): void {
    const header = this.header;
    if (this.mode === 'append-proof' && (header.subarray(8, 24).some(Boolean)
        || header.readUInt16LE(28) !== 0xfffe || header.readUInt16LE(32) !== CFB_MINI_SHIFT
        || header.subarray(34, 40).some(Boolean) || header.readUInt32LE(40) !== 0 || this.cutoff !== 4096)) {
      throw new CfbProofError('DOC_BOOKMARK_CFB_UNSUPPORTED', 'Only verified CFB v3 sector and mini-stream headers are supported.');
    }
    if (header.subarray(8, 24).some(Boolean)) this.recover('incorrect CLSID in OLE header');
    if (header.readUInt16LE(28) !== 0xfffe || header.readUInt16LE(32) !== CFB_MINI_SHIFT) {
      this.recover('incorrect byte order or mini sector size in OLE header');
    }
    if (header.subarray(34, 40).some(Boolean) || (this.major === 3 && header.readUInt32LE(40) !== 0)) {
      this.recover('incorrect reserved fields in OLE header');
    }
    if (this.cutoff !== 4096) this.recover('incorrect mini-stream cutoff in OLE header');
  }

  position(sid: number): number {
    if (sid >= this.sectorCount) this.fail('CFB sector reference is outside the existing file.');
    return (sid + 1) * this.sectorSize;
  }

  sector(sid: number, full = true): Buffer {
    const position = this.position(sid);
    const available = Math.min(this.source.size - position, this.sectorSize);
    if (full && available !== this.sectorSize) this.fail('CFB allocation metadata occupies an incomplete sector.');
    return this.source.read(position, available);
  }

  private claim(sid: number): void {
    this.position(sid);
    if (this.owners[sid]) this.fail('CFB allocation chains overlap or contain a cycle.');
    this.owners[sid] = 1;
  }

  private loadFat(): Uint32Array {
    const header = this.header;
    const valuesPerSector = this.sectorSize / 4;
    const fatCount = header.readUInt32LE(44);
    const difatCount = header.readUInt32LE(72);
    if (fatCount > this.sectorCount || difatCount > this.sectorCount || !fatCount) this.fail('CFB allocation table counts are invalid.');
    if (this.mode === 'padding' && fatCount !== Math.ceil(this.sectorCount / valuesPerSector)) {
      this.fail('CFB allocation tables exceed the minimal proof coverage.');
    }
    const slots = valuesPerSector - 1;
    const minimumDifat = Math.max(0, Math.ceil((fatCount - HEADER_FAT_SLOTS) / slots));
    if (this.mode === 'append-proof' ? difatCount < minimumDifat : difatCount !== minimumDifat) {
      this.fail('CFB DIFAT count does not cover the declared FAT.');
    }
    const fat = new Uint32Array(Math.min(this.sectorCount, fatCount * valuesPerSector)).fill(CFB_FREE);
    const { fatIds, difatIds } = this;
    let coverage = 0;
    const loadSlots = (bytes: Buffer, count: number, offset = 0) => {
      for (let index = 0; index < count; index++) {
        const sid = bytes.readUInt32LE(offset + index * 4);
        if (fatIds.length === fatCount) {
          if ((this.mode === 'padding' || this.mode === 'append-proof') && sid !== CFB_FREE) this.fail('CFB DIFAT lists undeclared FAT sectors.');
          continue;
        }
        if (sid === CFB_FREE || sid === CFB_END) {
          if (this.mode === 'padding' || this.mode === 'append-proof') this.fail('CFB DIFAT lists undeclared FAT sectors.');
          break;
        }
        this.claim(sid);
        fatIds.push(sid);
        const sector = this.sector(sid);
        for (let offset = 0; offset < sector.length; offset += 4, coverage++) {
          const value = sector.readUInt32LE(offset);
          if (coverage < fat.length) fat[coverage] = value;
          else if ((this.mode === 'padding' || this.mode === 'append-proof') && value !== CFB_FREE) this.fail('CFB FAT contains allocations beyond the existing file.');
        }
      }
    };
    loadSlots(header, HEADER_FAT_SLOTS, 76);
    let next = header.readUInt32LE(68);
    for (let index = 0; index < difatCount; index++) {
      this.claim(next);
      difatIds.push(next);
      const sector = this.sector(next);
      loadSlots(sector, slots);
      next = sector.readUInt32LE(slots * 4);
    }
    if ((difatCount || this.mode === 'padding' || this.mode === 'append-proof') && next !== CFB_END
        && (this.mode === 'padding' || this.mode === 'append-proof' || next !== CFB_FREE)) {
      this.fail('CFB DIFAT chain does not end at its declared length.');
    }
    if (fatIds.length !== fatCount) this.fail('CFB DIFAT omits declared FAT sectors.');
    if ((this.mode === 'padding' || this.mode === 'append-proof') && fat.length < this.sectorCount) this.fail('CFB FAT does not cover the existing file.');
    if (this.mode !== 'directory') {
      if (fatIds.some(id => fat[id] !== FAT_SECTOR) || difatIds.some(id => fat[id] !== DIFAT_SECTOR)) {
        this.recover('incorrect CFB FAT metadata sector markers');
      }
    }
    return fat;
  }

  chain(start: number, options: { count?: number; metadata?: boolean; size?: number; slotBudget?: number } = {}): number[] {
    const { count, metadata, size, slotBudget } = options;
    const ids: number[] = [];
    let next = start;
    if (count === 0 && (next === CFB_FREE || next === 0) && this.mode === 'streams') {
      this.recover('empty CFB stream contains an allocation reference');
      return ids;
    }
    while (next !== CFB_END) {
      if (this.mode === 'append-proof' && ids.length >= (this.proof.maxChainSectors ?? 200000)) {
        this.fail('CFB sector chain exceeds its preparation bound.');
      }
      if (next >= this.fat.length || this.owners[next]) {
        if (this.mode === 'directory') break;
        this.fail('CFB allocation chains overlap, contain a cycle or reference missing data.');
      }
      if (count !== undefined && ids.length >= count) this.fail('CFB stream chain exceeds its declared length.');
      if (slotBudget !== undefined && ids.length >= slotBudget) {
        if (this.mode === 'padding') this.fail('CFB directory exceeds its proof budget.');
        cfbBudget('CFB directory exceeds its entry budget.', this.mode);
      }
      this.claim(next);
      if (metadata) this.sector(next, this.mode !== 'directory');
      ids.push(next);
      if (this.remainder && next === this.sectorCount - 1 && size !== undefined) {
        if (ids.length !== count) this.fail('CFB partial sector occurs before a stream’s final sector.');
        if (size - (ids.length - 1) * this.sectorSize > this.remainder) this.fail('CFB incomplete sector is missing live stream bytes.');
        this.partialClaimed = true;
      }
      next = this.fat[next]!;
    }
    if (count !== undefined && ids.length !== count) this.fail('CFB stream chain is shorter than its declared length.');
    return ids;
  }

  verifyCoverage(): void {
    if (this.fat.some((value, sid) => value !== CFB_FREE && !this.owners[sid])) {
      this.recover('CFB FAT contains unreachable allocated sectors');
    }
    // A short final sector may also be explicitly FREE, outside every
    // metadata and data chain. Never use that exception for allocated bytes.
    const last = this.sectorCount - 1;
    const freeTail = this.remainder && !this.owners[last] && this.fat[last] === CFB_FREE;
    if ((this.mode === 'padding' || this.mode === 'streams' && this.remainder) && !this.partialClaimed && !freeTail) {
      this.fail('CFB incomplete sector is not proven unused.');
    }
  }
}
