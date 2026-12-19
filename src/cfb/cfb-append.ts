import { CFB_END, CFB_FREE, DIFAT_SECTOR, FAT_SECTOR, HEADER_FAT_SLOTS, type CfbAllocation } from './cfb-allocation.js';
import { CfbProofError } from './cfb-source.js';

export interface CfbAppendLimits {
  maxAppendedSectors?: number;
  maxPreparedBytes: number;
}

export interface CfbExtension {
  bytes: Buffer;
  appendedSectors: number;
  appendedFatSectors: number;
  appendedDifatSectors: number;
}

export function extendCfbAllocation(allocation: CfbAllocation, chain: number[], totalStreamBytes: number, limits: CfbAppendLimits): CfbExtension {
  const { sectorSize, sectorCount, source } = allocation;
  const values = sectorSize / 4;
  const appendedSectors = Math.ceil(totalStreamBytes / sectorSize) - chain.length;
  if (appendedSectors > (limits.maxAppendedSectors ?? 4096)) {
    throw new CfbProofError('DOC_BOOKMARK_FAT_CAPACITY', 'Table expansion exceeds its sector budget.', { additionalSectors: appendedSectors });
  }
  const afterData = sectorCount + appendedSectors;
  const originalFatCount = allocation.fatIds.length;
  const originalDifatCount = allocation.difatIds.length;
  const { fatCount, difatCount, total } = allocationSize(afterData, sectorSize, originalFatCount, originalDifatCount);
  if (total > (allocation.proof.maxSectors ?? 200000)) {
    throw new CfbProofError('DOC_BOOKMARK_BUDGET_EXCEEDED', 'Prepared CFB sector count exceeds its budget.', { sectorCount: total });
  }
  const length = (total + 1) * sectorSize;
  if (length > limits.maxPreparedBytes) {
    throw new CfbProofError('DOC_BOOKMARK_BUDGET_EXCEEDED', 'Prepared CFB exceeds its output-byte budget.');
  }
  const bytes = Buffer.alloc(length);
  source.readInto(0, source.size, bytes, 0);
  const sectorOffset = (id: number) => (id + 1) * sectorSize;
  const fatIds = [...allocation.fatIds];
  const difatIds = [...allocation.difatIds];
  for (let id = afterData; fatIds.length < fatCount; id++) {
    fatIds.push(id);
    bytes.fill(0xff, sectorOffset(id), sectorOffset(id + 1));
  }
  for (let id = afterData + fatCount - originalFatCount; difatIds.length < difatCount; id++) difatIds.push(id);
  const setFat = (id: number, value: number) => {
    const offset = sectorOffset(fatIds[Math.floor(id / values)]!) + id % values * 4;
    bytes.writeUInt32LE(value, offset);
  };
  if (appendedSectors) {
    setFat(chain.at(-1)!, sectorCount);
    for (let id = sectorCount; id < afterData; id++) {
      setFat(id, id + 1 === afterData ? CFB_END : id + 1);
      chain.push(id);
    }
  }
  for (const id of fatIds.slice(originalFatCount)) setFat(id, FAT_SECTOR);
  for (const id of difatIds.slice(originalDifatCount)) setFat(id, DIFAT_SECTOR);
  indexAllocation(bytes, sectorSize, fatIds, difatIds);
  return { bytes, appendedSectors, appendedFatSectors: fatCount - originalFatCount, appendedDifatSectors: difatCount - originalDifatCount };
}

export function allocationSize(afterData: number, sectorSize: number, originalFatCount = 0, originalDifatCount = 0) {
  const values = sectorSize / 4, difatSlots = values - 1;
  let fatCount = originalFatCount;
  let difatCount = originalDifatCount;
  let total: number;
  while (true) {
    total = afterData + fatCount - originalFatCount + difatCount - originalDifatCount;
    const requiredFat = Math.ceil(total / values);
    const requiredDifat = Math.max(0, Math.ceil((requiredFat - HEADER_FAT_SLOTS) / difatSlots));
    if (requiredFat <= fatCount && requiredDifat <= difatCount) break;
    fatCount = Math.max(fatCount, requiredFat);
    difatCount = Math.max(difatCount, requiredDifat);
  }
  return { fatCount, difatCount, total };
}

export function indexAllocation(bytes: Buffer, sectorSize: number, fatIds: readonly number[], difatIds: readonly number[]) {
  const difatSlots = sectorSize / 4 - 1;
  const sectorOffset = (id: number) => (id + 1) * sectorSize;
  bytes.writeUInt32LE(fatIds.length, 44);
  bytes.writeUInt32LE(difatIds[0] ?? CFB_END, 68);
  bytes.writeUInt32LE(difatIds.length, 72);
  for (let index = 0; index < HEADER_FAT_SLOTS; index++) {
    bytes.writeUInt32LE(fatIds[index] ?? CFB_FREE, 76 + index * 4);
  }
  for (let index = 0; index < difatIds.length; index++) {
    const offset = sectorOffset(difatIds[index]!);
    for (let slot = 0; slot < difatSlots; slot++) {
      bytes.writeUInt32LE(fatIds[HEADER_FAT_SLOTS + index * difatSlots + slot] ?? CFB_FREE, offset + slot * 4);
    }
    bytes.writeUInt32LE(difatIds[index + 1] ?? CFB_END, offset + difatSlots * 4);
  }
}
