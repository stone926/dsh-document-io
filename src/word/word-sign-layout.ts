import displayWidth from 'string-width';
import type { Segment } from './word-projection-core.js';
import type { WordObject } from './word-types.js';

// Floating signs are stored at a paragraph anchor, often before the first
// word. Match a whole row of signs to explicit, otherwise empty gaps. A
// missing or extra slot leaves all the pictures at their original anchors.
export function placePictureSigns(parts: Segment[], paragraph: string) {
  if (parts.length > 512 || parts.reduce((length, p) => length + p.text.length, 0) > 512) return;
  const signs = parts.filter(p => p.pictureSign && p.anchoredTo === paragraph)
    .sort((a, b) => a.pictureSign!.x - b.pictureSign!.x);
  if (!signs.length || signs.length > 8) return;
  const body = parts.filter(p => !p.pictureSign || p.anchoredTo !== paragraph);
  if (body.some(p => p.tableBlock || p.resourceLink || p.externalHref || p.inlineMarker || p.anchoredTo || p.text.includes('\n'))) return;
  const text = body.map(p => p.text).join('');
  const slots = [...text.matchAll(/(?<=\S) {3,8}(?=\S)/gu)];
  if (slots.length !== signs.length) return;
  for (const [i, part] of signs.entries()) {
    const { width, height, x, y } = part.pictureSign!, previous = signs[i - 1]?.pictureSign;
    const prefix = text.slice(0, slots[i]!.index), advance = width / slots[i]![0].length;
    // Widths and offsets in VML are points. Use the range of plausible
    // advances only to reject a match, never to select the nearest gap.
    const columns = displayWidth(prefix.replace(/\t/gu, '    '));
    if (height < 5 || height > 24 || x < 0 || y < -height / 2 || y > height
      || advance < 2 || advance > 9 || x < columns * 2 - width || x > columns * 10 + 48
      || previous && (previous.x + previous.width > x || Math.abs(previous.y - y) > height / 2)) return;
  }
  const output: Segment[] = [];
  let offset = 0, index = 0;
  for (const [n, part] of body.entries()) {
    const end = offset + part.text.length;
    let cursor = offset;
    while (slots[index] && slots[index]!.index! < end) {
      const at = slots[index]!.index!, stop = at + slots[index]![0].length;
      if (stop > end || part.generated || part.decorations?.length || part.script || part.math) return;
      if (at > cursor) output.push({ ...part, text: text.slice(cursor, at) });
      const sign = signs[index++]!;
      const left = /[(（]/u.test(text[at - 1]!) ? '' : ' ';
      const right = (stop === end && body[n + 1]?.script) || /[)）]/u.test(text[stop]!) ? '' : ' ';
      output.push({ ids: [...new Set([...sign.ids, ...part.ids])], text: left + sign.pictureSign!.symbol + right, generated: true });
      cursor = stop;
    }
    if (cursor === offset) output.push(part);
    else if (cursor < end) output.push({ ...part, text: text.slice(cursor, end) });
    offset = end;
  }
  parts.splice(0, parts.length, ...output);
  return true;
}

// A floating VML picture can be anchored in one cell and explicitly
// positioned outside it. Resolve only an entire unmerged, fixed-width row
// with one sign and a single matching gap in the containing column.
function placeRowSign(table: WordObject, cells: WordObject[], parts: Map<string, Segment[]>, sign: Segment) {
  const frame = sign.pictureSign, { fixedStartTwips, gridWidths } = table.attributes;
  if (!frame?.outsideCell || typeof fixedStartTwips !== 'number' || !Array.isArray(gridWidths)
    || !gridWidths.length || !gridWidths.every(w => Number.isSafeInteger(w) && w > 0) || cells.length !== gridWidths.length || cells.length > 256) return;
  const row = new Map<number, WordObject>();
  for (const cell of cells) {
    const a = cell.attributes, col = Number(a.column);
    if (!Number.isInteger(col) || col < 1 || col > cells.length || row.has(col)
      || cell.childIds.length !== 1 || a.gridBefore || a.gridAfter || a.merge
      || Number(a.columnSpan ?? 1) !== 1 || Number(a.rowSpan ?? 1) !== 1) return;
    row.set(col, cell);
  }
  let left = fixedStartTwips / 20;
  for (let i = 0; i < gridWidths.length; i++) {
    const width = gridWidths[i];
    const right = left + width / 20;
    // Column bounds must contain the full sign using either the column
    // margin or the table's indented origin as the horizontal reference.
    if (frame.x >= left && frame.x + fixedStartTwips / 20 + frame.width <= right) {
      const cell = row.get(i + 1)!, target = parts.get(cell.sourceId)!;
      const local = { ...sign, anchoredTo: frame.paragraph, pictureSign: { ...frame, x: frame.x - left } };
      const attempt = [...target.filter(p => p !== sign), local];
      if (placePictureSigns(attempt, frame.paragraph)) {
        target.splice(0, target.length, ...attempt);
        return true;
      }
      return;
    }
    left = right;
  }
}

export function placeTableSigns(table: WordObject, cells: readonly WordObject[], byCell: Map<string, Segment[]>,
  fallback: (output: Segment[], sign: Segment) => void) {
  const signsByRow = new Map<unknown, Segment[]>();
  for (const cell of cells) {
    for (const part of byCell.get(cell.sourceId)!) if (part.pictureSign) {
      const key = cell.attributes.row, row = signsByRow.get(key) ?? [];
      row.push(part);
      signsByRow.set(key, row);
    }
  }
  if (!signsByRow.size) return;
  const groups = new Map<unknown, WordObject[]>();
  for (const cell of cells) {
    const key = cell.attributes.row;
    if (!signsByRow.has(key)) continue;
    const row = groups.get(key) ?? [];
    row.push(cell);
    groups.set(key, row);
  }
  for (const [key, row] of groups) {
    const signs = signsByRow.get(key)!;
    const placed = signs.length === 1 && placeRowSign(table, row, byCell, signs[0]!);
    for (const cell of row) {
      const parts = byCell.get(cell.sourceId)!;
      if (!parts.some(p => p.pictureSign)) continue;
      const output: Segment[] = [];
      for (const part of parts) {
        if (!part.pictureSign) output.push(part);
        else if (!placed) fallback(output, part);
      }
      byCell.set(cell.sourceId, output);
    }
  }
}
