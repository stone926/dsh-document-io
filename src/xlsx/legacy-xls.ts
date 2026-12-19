import iconv from 'iconv-lite';
import { DocumentError } from '../errors.js';
import type { CfbStream } from '../cfb/cfb-file.js';
import { cfbBudget } from '../cfb/cfb-source.js';
import { corruptLegacy, encryptedLegacy, rejectLegacy } from '../office/legacy-office-errors.js';

export const MAX_RECORDS = 1_000_000;
const BOF = 0x0809;
const CODEPAGE = 0x0042;
const BOUNDSHEET = 0x0085;
const SERIES_TEXT = 0x100d;
const EOF = 0x000a;
const FILEPASS = 0x002f;
const UTF16 = new TextDecoder('utf-16le', { fatal: true, ignoreBOM: true });
const UTF8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

export interface StandaloneBiffChartSummary {
  title?: string;
  seriesLabels: string[];
}

export function standaloneBiffChart(stream: CfbStream): boolean {
  if (stream.size < 8) return false;
  const header = stream.read(0, 8);
  const length = header.readUInt16LE(2), version = header.readUInt16LE(4);
  return header.readUInt16LE(0) === BOF && length >= 4 && length + 4 <= stream.size
    && (version === 0x0500 || version === 0x0600) && header.readUInt16LE(6) === 0x0020;
}

function decodeBiffShortString(version: number, codepage: number | undefined, payload: Buffer, startOffset: number): string | undefined {
  if (startOffset >= payload.length) return undefined;
  const charCount = payload[startOffset]!;
  if (charCount === 0) return undefined;
  if (version === 0x0600) {
    if (startOffset + 2 > payload.length) return undefined;
    const flags = payload[startOffset + 1]!;
    const wide = (flags & 0x01) !== 0;
    const byteLen = charCount * (wide ? 2 : 1);
    const dataStart = startOffset + 2;
    if (dataStart + byteLen > payload.length) return undefined;
    try {
      const text = wide
        ? UTF16.decode(payload.subarray(dataStart, dataStart + byteLen))
        : payload.toString('latin1', dataStart, dataStart + byteLen);
      const cleaned = text.replace(/[\u0000-\u001f\u007f]+/gu, ' ').trim();
      return cleaned || undefined;
    } catch {
      return undefined;
    }
  }
  const dataStart = startOffset + 1;
  if (dataStart + charCount > payload.length) return undefined;
  try {
    const cleaned = decodeBiffBytes(payload.subarray(dataStart, dataStart + charCount), codepage)
      .replace(/[\u0000-\u001f\u007f]+/gu, ' ')
      .trim();
    return cleaned || undefined;
  } catch {
    return undefined;
  }
}

export function inspectStandaloneBiffChart(stream: CfbStream, maxLabels = 32): StandaloneBiffChartSummary | undefined {
  if (!standaloneBiffChart(stream)) return undefined;
  let version = 0;
  let codepage: number | undefined;
  let records = 0;
  const labels: string[] = [];
  const seen = new Set<string>();
  for (let offset = 0; offset < stream.size;) {
    if (stream.size - offset < 4) break;
    const header = stream.read(offset, 4);
    const kind = header.readUInt16LE(0);
    const size = header.readUInt16LE(2);
    const start = offset + 4;
    const end = start + size;
    if (size > 8224 || end > stream.size || ++records > MAX_RECORDS) break;
    if (records === 1) {
      if (kind !== BOF || size < 4) return undefined;
      version = stream.read(start, 4).readUInt16LE(0);
    } else if (kind === FILEPASS) {
      return undefined;
    } else if (kind === EOF) {
      break;
    } else if (kind === CODEPAGE && size === 2) {
      codepage = stream.read(start, 2).readUInt16LE(0);
    } else if (kind === SERIES_TEXT && size >= 4 && labels.length < maxLabels) {
      // BIFF SeriesText: [2-byte id=0][short string]
      const payload = stream.read(start, size);
      const text = decodeBiffShortString(version, codepage, payload, 2);
      if (text && !seen.has(text)) {
        seen.add(text);
        labels.push(text.slice(0, 120));
      }
    }
    offset = end;
  }
  const [title, ...rest] = labels;
  return { ...(title ? { title } : {}), seriesLabels: rest };
}

function unavailable(): never {
  return rejectLegacy('worksheet-mapping-unavailable', 'Legacy worksheet name, kind, or visibility could not be verified.',
    'DOCUMENT_PAGE_MAPPING_UNAVAILABLE');
}

export function decodeBiffBytes(bytes: Buffer, codepage?: number): string {
  if (bytes.every(byte => byte < 128)) return bytes.toString('ascii');
  if (codepage === 65001) {
    try { return UTF8.decode(bytes); } catch { return unavailable(); }
  }
  const encoding = codepage === 10000 || codepage === 32768 ? 'macroman' : `cp${codepage === 32769 ? 1252 : codepage}`;
  if (!iconv.encodingExists(encoding)) unavailable();
  const name = iconv.decode(bytes, encoding, { stripBOM: false });
  if (name.includes('\ufffd')) unavailable();
  return name;
}

interface WorksheetMetadata {
  name: string;
  order: number;
  state: 'visible' | 'hidden' | 'veryHidden';
  type: 'worksheet' | 'other';
}

export interface SheetRef {
  offset: number;
  order: number;
  kind: number;
  name: string;
  state: WorksheetMetadata['state'];
}

export function resolveSheetRefs(
  size: number, version: number, subtype: number, codepage: number | undefined, refs: readonly Buffer[],
): SheetRef[] {
  if (!(version === 0x0500 || version === 0x0600) || subtype !== 5 || !refs.length) unavailable();
  const names = new Set<string>();
  const offsets = new Set<number>();
  const sheets: SheetRef[] = [];
  for (const [index, bytes] of refs.entries()) {
    if (bytes.length < 8) unavailable();
    const offset = bytes.readUInt32LE(0);
    const state = (['visible', 'hidden', 'veryHidden'] as const)[bytes[4]!];
    const kind = bytes[5]!;
    const length = bytes[6]!;
    if (!state || length < 1 || length > 31 || offset + 8 > size || offsets.has(offset)) unavailable();
    let name: string;
    if (version === 0x0600) {
      const wide = bytes[7]!;
      if (wide > 1 || bytes.length !== 8 + length * (1 + wide)) unavailable();
      try {
        name = wide ? UTF16.decode(bytes.subarray(8)) : bytes.toString('latin1', 8);
      } catch {
        return unavailable();
      }
    } else {
      if (bytes.length !== 7 + length) unavailable();
      name = decodeBiffBytes(bytes.subarray(7), codepage);
    }
    const key = name.toUpperCase();
    if (names.has(key)) unavailable();
    names.add(key);
    offsets.add(offset);
    sheets.push({ offset, order: index + 1, kind, name, state });
  }
  return sheets;
}

function lastNonzero(stream: CfbStream): number {
  for (let end = stream.size; end > 0;) {
    const start = Math.max(0, end - 8192);
    const bytes = stream.read(start, end - start);
    for (let index = bytes.length - 1; index >= 0; index--) {
      if (bytes[index]) return start + index;
    }
    end = start;
  }
  return -1;
}

function decodeBoundSheetName(version: number, codepage: number | undefined, bytes: Buffer): string | undefined {
  if (bytes.length < 8) return undefined;
  const length = bytes[6]!;
  if (length < 1 || length > 31) return undefined;
  if (version === 0x0600) {
    const wide = bytes[7]!;
    if (wide > 1 || bytes.length !== 8 + length * (1 + wide)) return undefined;
    try {
      return wide ? UTF16.decode(bytes.subarray(8)) : bytes.toString('latin1', 8);
    } catch {
      return undefined;
    }
  }
  if (bytes.length !== 7 + length) return undefined;
  try {
    return decodeBiffBytes(bytes.subarray(7), codepage);
  } catch {
    return undefined;
  }
}

export function inspectBiffSheetNames(stream: CfbStream, maxSheets: number, maxNames = 8): string[] | undefined {
  const refs: Buffer[] = [];
  let version = 0;
  let subtype = 0;
  let codepage: number | undefined;
  let records = 0;
  for (let offset = 0; offset < stream.size;) {
    if (stream.size - offset < 4) break;
    const header = stream.read(offset, 4);
    const kind = header.readUInt16LE(0);
    const size = header.readUInt16LE(2);
    const start = offset + 4;
    const end = start + size;
    if (size > 8224 || end > stream.size || ++records > MAX_RECORDS) return undefined;
    if (records === 1) {
      if (kind !== BOF || size < 4) return undefined;
      const payload = stream.read(start, 4);
      version = payload.readUInt16LE(0);
      subtype = payload.readUInt16LE(2);
      if (!(version === 0x0500 || version === 0x0600) || subtype !== 5) return undefined;
    } else if (kind === EOF) {
      break;
    } else if (kind === CODEPAGE && size === 2) {
      codepage = stream.read(start, 2).readUInt16LE(0);
    } else if (kind === BOUNDSHEET) {
      if (refs.length >= maxSheets) break;
      if (size <= 70) refs.push(stream.read(start, size));
    }
    offset = end;
  }
  const names: string[] = [];
  for (const bytes of refs) {
    if (names.length >= maxNames) break;
    const name = decodeBoundSheetName(version, codepage, bytes)?.trim();
    if (name && !/[\u0000-\u001f\u007f]/u.test(name)) names.push(name.slice(0, 60));
  }
  return names.length ? names : undefined;
}

interface BiffInspection {
  worksheet?: WorksheetMetadata | null;
  sourceChartSheets?: { name: string; order: number }[];
}

export function inspectBiff(stream: CfbStream, maxSheets: number, selected?: string): BiffInspection {
  const refs: Buffer[] = [];
  const refOffsets = new Set<number>();
  const sheetBofs = new Map<number, Buffer>();
  let inventoryComplete = true;
  let firstBof = false;
  let inGlobals = true;
  let version = 0;
  let subtype = 0;
  let codepage: number | undefined;
  let meaningfulEnd: number | undefined;
  let records = 0;
  for (let offset = 0; offset < stream.size;) {
    if (stream.size - offset < 4) {
      if (stream.read(offset, stream.size - offset).some(Boolean)) corruptLegacy('BIFF record header is truncated.');
      break;
    }
    const header = stream.read(offset, 4);
    const kind = header.readUInt16LE(0);
    const size = header.readUInt16LE(2);
    const start = offset + 4;
    const end = start + size;
    if (!kind && !size) {
      meaningfulEnd ??= lastNonzero(stream);
      if (start > meaningfulEnd) break;
    }
    if (size > 8224 || end > stream.size) corruptLegacy('BIFF record size is invalid.');
    if (++records > MAX_RECORDS) cfbBudget('BIFF records exceed their count budget.');
    if (records === 1) {
      firstBof = kind === BOF || kind === 0x0409 || kind === 0x0209 || kind === 0x0009;
      if (firstBof && size < 4) corruptLegacy('BIFF workbook BOF payload is truncated.');
      if (kind === BOF) {
        const payload = stream.read(start, 4);
        version = payload.readUInt16LE(0);
        subtype = payload.readUInt16LE(2);
      }
    }
    if (kind === FILEPASS) encryptedLegacy('Encrypted BIFF workbooks are unsupported.');
    if (inGlobals) {
      if (kind === EOF) inGlobals = false;
      else if (kind === CODEPAGE && size === 2) {
        codepage = stream.read(start, 2).readUInt16LE(0);
      } else if (kind === BOUNDSHEET && refs.length >= maxSheets) {
        if (selected !== undefined) cfbBudget('BIFF worksheet metadata exceeds its count budget.');
        inventoryComplete = false;
      } else if (kind === BOUNDSHEET) {
        const ref = stream.read(start, size <= 70 ? size : 0);
        refs.push(ref);
        if (ref.length >= 4) refOffsets.add(ref.readUInt32LE(0));
      }
    }
    if (!inGlobals && kind === BOF && size >= 4 && refOffsets.has(offset)) sheetBofs.set(offset, stream.read(start, 4));
    offset = end;
  }
  if (!firstBof) corruptLegacy('BIFF workbook BOF is missing.');
  if (selected === undefined && (!inventoryComplete || inGlobals || !refs.some(ref => ref[5] === 2))) return {};
  if (inGlobals) unavailable();
  let sheets: SheetRef[];
  try {
    sheets = resolveSheetRefs(stream.size, version, subtype, codepage, refs);
  } catch (error) {
    // Whole-workbook inspection can still normalize files without a reliable
    // sheet map. Rendering a named range requires verified identity.
    if (selected === undefined && error instanceof DocumentError && error.code === 'DOCUMENT_PAGE_MAPPING_UNAVAILABLE') return {};
    throw error;
  }
  if (selected === undefined) {
    const sourceChartSheets = sheets.flatMap(({ name, order, offset, kind }) => {
      const bof = sheetBofs.get(offset);
      return kind === 2 && bof?.readUInt16LE(0) === version && bof.readUInt16LE(2) === 0x0020 ? [{ name, order }] : [];
    });
    return sourceChartSheets.length ? { sourceChartSheets } : {};
  }
  const sheetRef = sheets.find(sheet => sheet.name === selected);
  if (!sheetRef) return { worksheet: null };
  const payload = sheetBofs.get(sheetRef.offset);
  if (!payload || payload.readUInt16LE(0) !== version) unavailable();
  return { worksheet: { name: sheetRef.name, order: sheetRef.order, state: sheetRef.state,
    type: sheetRef.kind === 0 && payload.readUInt16LE(2) === 0x0010 ? 'worksheet' : 'other' } };
}
