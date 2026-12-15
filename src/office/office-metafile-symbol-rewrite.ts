import { GDI_CHARSET_DEFAULT } from '../font/font-charset.js';
import { symbolEncodingByte, symbolFontTable } from '../font/symbol-maps.js';

const ETO_GLYPH_INDEX = 0x0010;
const ETO_PDY = 0x2000;

export interface EmfSymbolFallbackPlan {
  canonicalSymbol: string;
  replacementFace: string;
  verifiedPoints: ReadonlySet<number>;
}

function rewriteTextOut(record: Buffer, type: 83 | 84, plan: EmfSymbolFallbackPlan): Buffer | undefined {
  const chars = record.readUInt32LE(44);
  const offString = record.readUInt32LE(48);
  const options = record.readUInt32LE(52);
  const offDx = record.readUInt32LE(72);
  const stride = type === 84 ? 2 : 1;
  const dxBytes = offDx ? chars * (options & ETO_PDY ? 8 : 4) : 0;
  if (options & ETO_GLYPH_INDEX || offString < 76 || offString + chars * stride > record.length) return;
  if (offDx && (offDx < 76 || offDx + dxBytes > record.length
    || offDx < offString + chars * stride && offString < offDx + dxBytes)) return;
  const table = symbolFontTable(plan.canonicalSymbol);
  if (!table) return;
  const text = Buffer.alloc(chars * 2);
  for (let index = 0; index < chars; index++) {
    const raw = type === 84 ? record.readUInt16LE(offString + index * 2) : record[offString + index]!;
    const byte = symbolEncodingByte(table, raw);
    const mapped = byte === undefined ? undefined : table.bytes.get(byte);
    const value = mapped?.length === 1 ? mapped.charCodeAt(0) : mapped === undefined && raw === 0x20 ? raw : undefined;
    if (value === undefined || value !== 0x20 && !plan.verifiedPoints.has(value)) return;
    text.writeUInt16LE(value, index * 2);
  }
  if (type === 84) {
    const patched = Buffer.from(record);
    text.copy(patched, offString);
    return patched;
  }
  const textEnd = 76 + Math.ceil(text.length / 4) * 4;
  const rebuilt = Buffer.alloc(textEnd + dxBytes);
  record.copy(rebuilt, 0, 0, 76);
  rebuilt.writeUInt32LE(84, 0);
  rebuilt.writeUInt32LE(rebuilt.length, 4);
  rebuilt.writeUInt32LE(76, 48);
  rebuilt.writeUInt32LE(dxBytes ? textEnd : 0, 72);
  text.copy(rebuilt, 76);
  if (dxBytes) record.copy(rebuilt, textEnd, offDx, offDx + dxBytes);
  return rebuilt;
}

export function rewriteEmfMissingSymbolFonts(emf: Buffer, replacements: ReadonlyMap<string, EmfSymbolFallbackPlan>):
  { data: Buffer; applied: ReadonlySet<string> } {
  const unchanged = { data: emf, applied: new Set<string>() };
  if (emf.length < 88 || emf.readUInt32LE(0) !== 1 || emf.toString('latin1', 40, 44) !== ' EMF') return unchanged;
  const headerSize = emf.readUInt32LE(4);
  const end = Math.min(emf.length, emf.readUInt32LE(48));
  if (headerSize < 88 || headerSize % 4 || headerSize > end) return unchanged;
  const chunks: { original: Buffer; replacement?: Buffer; family?: string }[] = [{ original: emf.subarray(0, headerSize) }];
  const fonts = new Map<number, string>();
  const blocked = new Set<string>();
  const rewritten = new Set<string>();
  const stack: (string | undefined)[] = [];
  let activeFamily: string | undefined;
  let hasEof = false;
  for (let pos = headerSize; pos + 8 <= end;) {
    const type = emf.readUInt32LE(pos);
    const size = emf.readUInt32LE(pos + 4);
    if (size < 8 || size % 4 || pos + size > end) return unchanged;
    const record = emf.subarray(pos, pos + size);
    const chunk: typeof chunks[number] = { original: record };
    if (type === 82 && size >= 104) {
      const handle = record.readUInt32LE(8);
      const family = record.subarray(40, 104).toString('utf16le').replace(/\0.*$/, '').trim().toLowerCase();
      const plan = replacements.get(family);
      if (plan) {
        fonts.set(handle, family);
        const patched = Buffer.from(record);
        patched[35] = GDI_CHARSET_DEFAULT;
        patched.fill(0, 40, 104);
        Buffer.from(plan.replacementFace.slice(0, 31), 'utf16le').copy(patched, 40);
        Object.assign(chunk, { replacement: patched, family });
      } else fonts.set(handle, '');
    } else if (type === 37 && size >= 12) {
      const handle = record.readUInt32LE(8);
      if (handle >= 0x8000000a && handle <= 0x80000011) activeFamily = undefined;
      else if (fonts.has(handle)) activeFamily = fonts.get(handle);
    } else if (type === 40 && size >= 12) {
      fonts.delete(record.readUInt32LE(8));
    } else if (type === 33) {
      stack.push(activeFamily);
    } else if (type === 34 && size >= 12) {
      const saved = record.readInt32LE(8);
      const index = saved < 0 ? stack.length + saved : saved - 1;
      if (index < 0 || index >= stack.length) return unchanged;
      activeFamily = stack[index];
      stack.length = index;
    } else if (activeFamily && !blocked.has(activeFamily)) {
      if (type === 83 || type === 84) {
        if (size < 76) blocked.add(activeFamily);
        else if (record.readUInt32LE(44) > 0) {
          const patched = rewriteTextOut(record, type, replacements.get(activeFamily)!);
          if (patched) {
            rewritten.add(activeFamily);
            Object.assign(chunk, { family: activeFamily, replacement: patched });
          } else blocked.add(activeFamily);
        }
      } else if (type === 96 || type === 97 || type === 108) blocked.add(activeFamily);
    }
    chunks.push(chunk);
    if (type === 14) {
      hasEof = true;
      break;
    }
    pos += size;
  }
  const applied = new Set([...rewritten].filter(family => !blocked.has(family)));
  if (!hasEof || !applied.size) return unchanged;
  const data = Buffer.concat(chunks.map(chunk => chunk.replacement && chunk.family && applied.has(chunk.family)
    ? chunk.replacement : chunk.original));
  data.writeUInt32LE(data.length, 48);
  return { data, applied };
}
