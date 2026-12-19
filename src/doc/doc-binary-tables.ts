import type { WordObject } from '../word/word-types.js';
import type { BinaryBody } from './doc-binary-body.js';
import type { ParagraphFormat } from './doc-binary-formatting.js';

export interface DocParagraph { object: WordObject; format?: ParagraphFormat; mark?: number }
interface TablePlan { rows: Row[]; locator: { cpStart: number; cpEnd: number } }
type Content = WordObject | TablePlan;
interface Cell { content: Content[]; vertical: number; horizontal: number; width?: number }
interface Row { cells: Cell[]; format: ParagraphFormat; before: number; after: number }
const cp = (o: Content) => Number(o.locator.cpStart);
const end = (o: Content) => Number(o.locator.cpEnd);

function layout(row: Row) {
  const { cells } = row;
  for (const prop of row.format.properties) {
    const opcode = Number(prop.opcode);
    if (![0xd608, 0xd635, 0xd62b, 0x5624, 0xf617, 0xf618].includes(opcode)) continue;
    const data = Buffer.from(prop.operandHex, 'hex');
    if (opcode === 0xd608) {
      const count = data[0], base = 3 + 2 * cells.length;
      if (count !== cells.length || data.length < base) continue;
      for (const [i, cell] of cells.entries()) {
        const width = data.readInt16LE(3 + 2 * i) - data.readInt16LE(1 + 2 * i);
        if (width > 0) cell.width = width;
        const flags = data[base + i * 20] ?? 0;
        cell.vertical = (flags >> 5) & 3;
        cell.horizontal = flags & 3;
      }
    } else if (opcode === 0xd62b && data.length === 2) {
      const target = cells[data[0]!];
      if (target) target.vertical = data[1]!;
    } else if ((opcode === 0xf617 || opcode === 0xf618) && data.length === 3 && data[0] === 3) {
      row[opcode === 0xf617 ? 'before' : 'after'] = data.readUInt16LE(1);
    } else if (opcode === 0xd635 && data.length === 5 && data[2] === 3 && data[1]! <= cells.length) {
      const width = data.readUInt16LE(3);
      for (let i = data[0]!; width && i < data[1]!; i++) cells[i]!.width = width;
    } else if (opcode === 0x5624 && data.length === 2 && data[1]! <= cells.length) {
      for (let i = data[0]!; i < data[1]!; i++) cells[i]!.horizontal = i === data[0] ? 2 : 1;
    }
  }
}

// Combine row-specific widths only when the outer edges coincide. Widths
// in automatic layouts are preferences and cannot prove additional columns.
function tableGeometry(rows: Row[]) {
  const edges = new Set<number>([0]);
  let total = 0;
  const bounds: number[][] = [];
  for (const row of rows) {
    let x = row.before;
    const starts = [x];
    for (const cell of row.cells) {
      if (!cell.width) return;
      x += cell.width;
      starts.push(x);
    }
    if (total && total !== x + row.after) return;
    total = x + row.after;
    edges.add(total);
    for (const edge of starts) edges.add(edge);
    if (edges.size > 256) return;
    bounds.push(starts);
  }
  const grid = Array.from(edges).sort((a, b) => a - b);
  const columns = new Map(grid.map((x, i) => [x, i]));
  return { widths: grid.slice(1).map((x, i) => x - grid[i]!), rows: bounds.map(row => row.map(x => columns.get(x)!)) };
}

function attach(body: BinaryBody, parent: WordObject, content: Content[]) {
  for (const element of content) {
    const item = 'sourceId' in element ? element : build(body, element);
    parent.childIds.push(item.sourceId);
    item.parentId = parent.sourceId;
  }
}

function build(body: BinaryBody, { rows, locator }: TablePlan) {
  const table = body.object('table', undefined, [], locator.cpStart, locator.cpEnd);
  const geometry = tableGeometry(rows);
  const records: Record<string, unknown>[] = [];
  Object.assign(table.attributes, { rows: records, coordinateBase: 1, gridWidths: geometry?.widths ?? [] });
  let active = new Map<string, WordObject>();
  for (const [y, row] of rows.entries()) {
    const grid = geometry?.rows[y], before = grid?.[0] ?? 0;
    const after = grid ? geometry!.widths.length - grid.at(-1)! : 0;
    const cellIds: string[] = [];
    records.push({ index: y + 1, cellIds, gridBefore: before, gridAfter: after, ...(row.format.header && { header: true }),
      propertyOffset: row.format.offset });
    const next = new Map<string, WordObject>();
    for (let i = 0; i < row.cells.length;) {
      const physical = row.cells[i]!;
      const start = i++;
      if (physical.horizontal >= 2) while (row.cells[i]?.horizontal === 1) i++;
      const column = (grid?.[start] ?? start) + 1, span = (grid?.[i] ?? i) + 1 - column;
      const content = physical.content;
      const cell = body.object('cell', undefined, [], cp(content[0]!), end(row.cells[i - 1]!.content.at(-1)!), table);
      cellIds.push(cell.sourceId);
      const attr = cell.attributes;
      Object.assign(attr, { tableId: table.sourceId, row: y + 1, column, rowSpan: 1, columnSpan: span,
        gridBefore: before, gridAfter: after });
      attach(body, cell, content);
      for (let k = start + 1; k < i; k++) {
        const extra = row.cells[k]!.content;
        if (extra.some(o => !('sourceId' in o) || o.childIds.length)) body.issue('TABLE_HMERGE_UNSUPPORTED',
          'A horizontal continuation contains separate source text.', cell);
        attach(body, cell, extra);
      }
      const key = column + ':' + span;
      if (physical.vertical === 3) {
        attr.merge = 'restart';
        next.set(key, cell);
      } else if (physical.vertical === 1) {
        const origin = active.get(key);
        if (origin) {
          attr.merge = 'continue';
          attr.mergeOriginId = origin.sourceId;
          (origin.attributes.rowSpan as number)++;
          next.set(key, origin);
        } else body.issue('TABLE_MERGE_ORPHAN', 'No compatible vertical merge origin for this cell.', cell);
      }
    }
    active = next;
  }
  return table;
}

// A 0x07 is a cell *or* row terminator. Nested tables instead mark
// paragraphs with PFInnerTableCell and PFInnerTtp. Consume only complete
// rows, leaving all source paragraphs readable if the structure breaks.
export function arrangeBinaryTables(body: BinaryBody, paragraphs: DocParagraph[]) {
  const roots: WordObject[] = [];
  let pos = 0;
  function consume(depth: number): TablePlan | undefined {
    // A complete nested row may still belong to an incomplete outer row.
    // Defer graph mutation until the whole enclosing row has been verified.
    const start = pos;
    const rows: Row[] = [];
    let cells: Cell[] = [], content: Content[] = [], complete = pos;
    while (pos < paragraphs.length) {
      const { format, object } = paragraphs[pos]!;
      if (!format || format.depth < depth) break;
      if (format.depth > depth) {
        if (depth >= 32) break;
        const child = consume(depth + 1);
        if (!child) break;
        content.push(child);
        continue;
      }
      pos++;
      if (format.row) {
        if (!cells.length || cells.length > 63 || content.length || object.childIds.length) break;
        cells.at(-1)!.content.push(object);
        const row = { cells, format, before: 0, after: 0 };
        layout(row);
        rows.push(row);
        cells = [];
        complete = pos;
      } else {
        content.push(object);
        if (format.cell) {
          cells.push({ content, horizontal: 0, vertical: 0 });
          content = [];
        }
      }
    }
    pos = complete;
    if (rows.length) return { rows, locator: {
      cpStart: cp(paragraphs[start]!.object), cpEnd: end(paragraphs[complete - 1]!.object),
    } };
  }
  while (pos < paragraphs.length) {
    const para = paragraphs[pos]!;
    if (para.format?.depth === 1) {
      const table = consume(1);
      if (table) { roots.push(build(body, table)); continue; }
      body.issue('TABLE_STRUCTURE_UNSUPPORTED', 'Incomplete binary table. Paragraphs follow in source order.', para.object);
      while (pos < paragraphs.length && paragraphs[pos]!.format?.depth) roots.push(paragraphs[pos++]!.object);
    } else {
      if (para.mark === 7) body.issue('TABLE_STRUCTURE_UNSUPPORTED', 'Cell mark has no verified row.', para.object);
      roots.push(para.object);
      pos++;
    }
  }
  body.story.rootIds = roots.map(o => o.sourceId);
}
