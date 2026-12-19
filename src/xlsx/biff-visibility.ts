import { DocumentError } from '../errors.js';
import { normalizeSelection } from '../selection.js';
import { parseRange } from '../grid.js';
import type { Selection } from '../grid-types.js';
import type { DocumentConfig } from '../service-types.js';
import { requireBytes } from './biff-records.js';
import { biffGlobals } from './biff-workbook.js';

// Only mutate a private copy of the verified stream. Fixed-length flags
// preserve every BOUNDSHEET offset, formula token and stored cell value.
export function prepareBiffRange(bytes: Buffer, config: DocumentConfig, selection?: Selection) {
  const chosen = normalizeSelection('xls', selection, config);
  if (!chosen?.sheet) throw new DocumentError('INVALID_ARGS', 'Workbook image preparation requires an exact worksheet name.');
  const box = chosen.range && parseRange(chosen.range);
  const book = biffGlobals(bytes, config, true);
  try {
    const target = book.sheets.find(sheet => sheet.name === chosen.sheet);
    const metadata = { format: 'xls', warnings: [...book.file.warnings],
      worksheet: target ? { type: target.type, name: target.name, state: target.state, order: target.order } : null };
    if (!target || target.type !== 'worksheet') return { metadata };
    const preparation = { hiddenSheetRevealed: target.state !== 'visible', revealedRowRecords: 0, revealedColumnSpans: 0,
      defaultRowsHidden: false, defaultColumnsHidden: false, worksheetFilterRemoved: false };
    let prepared: Buffer | undefined;
    const write = (offset: number, data: Buffer) => {
      prepared ??= Buffer.from(bytes);
      book.reader.stream.writeInto(prepared, offset, data);
    };
    if (preparation.hiddenSheetRevealed) write(target.directoryOffset + 8, Buffer.from([0]));
    let filtered = false;
    for (const { type, offset, data } of book.reader.records(target.offset, target.end)) {
      if (type === 0x208) {
        requireBytes(data, 14);
        const row = data.readUInt16LE(0) + 1;
        if (box && (row < box.firstRow || row > box.lastRow)) continue;
        const zero = !(data.readUInt16LE(6) & 0x7fff);
        if (!zero && !(data[12]! & 32)) continue;
        data[12] = data[12]! & ~32;
        if (zero) data.writeUInt16LE(300, 6);
        write(offset + 4, data);
        preparation.revealedRowRecords++;
      } else if (type === 0x7d) {
        requireBytes(data, 10);
        const first = data.readUInt16LE(0) + 1, last = data.readUInt16LE(2) + 1;
        if (box && (last < box.firstCol || first > box.lastCol)) continue;
        const zero = !data.readUInt16LE(4);
        if (!zero && !(data[8]! & 1)) continue;
        data[8] = data[8]! & ~1;
        if (zero) data.writeUInt16LE(8 * 256, 4);
        write(offset + 4, data);
        preparation.revealedColumnSpans++;
      } else if (type === 0x225) {
        requireBytes(data, 4);
        if (data[0]! & 2 || !data.readUInt16LE(2)) {
          data[0] = data[0]! & ~2;
          if (!data.readUInt16LE(2)) data.writeUInt16LE(300, 2);
          write(offset + 4, data);
          preparation.defaultRowsHidden = true;
        }
      } else if (type === 0x9b || type === 0x9e) filtered = true;
    }
    if (filtered) metadata.warnings.push('Saved BIFF filters may affect the rendered rows.');
    return { metadata: { ...metadata, worksheetRenderPreparation: preparation }, prepared };
  } finally { book.file.close(); }
}
