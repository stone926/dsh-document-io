import { relativePosition } from '../office/office-reading-order.js';
import type { FieldEntry } from '../document-fields.js';
import type { PdfAnnotation, PdfPageVisual, PdfStructure, PdfVisualIndex } from './pdf-structure.js';

type Anchor = NonNullable<PdfVisualIndex['anchors']>[number];
type Row = { item: PdfAnnotation; ordinal: number; location?: string; anchor?: Anchor; parent?: Row; addressed?: true };

const kinds = new Map([['Text', 'note'], ['FreeText', 'text box'], ['StrikeOut', 'strikethrough'],
  ['Squiggly', 'wavy underline'], ['PolyLine', 'polyline'], ['Redact', 'redaction mark']]);

export function fieldGroup(item: PdfAnnotation) {
  return item.type === 'Link' ? 'links' : item.type === 'Widget' ? 'forms' : 'comments';
}

// One field can own several controls on a page. Count and read the same
// occurrences, preserving different values or visibility on different pages.
export function* pdfFields(structure?: PdfStructure) {
  const seen = new Set<string>();
  for (const [index, item] of (structure?.annotations ?? []).entries()) {
    if (item.type === 'Widget' && item.fieldId) {
      const key = JSON.stringify([item.fieldId, item.page, item.name, item.value, item.exportValue, item.displayValue, item.hidden]);
      if (seen.has(key)) continue;
      seen.add(key);
    }
    yield { item, index };
  }
}

function date(value: string | undefined) {
  const parts = value && /^D:(\d{4})(\d{2})(\d{2})(?:(\d{2})(\d{2})(\d{2})?)?(?:(Z)|([+-])(\d{2})'?(\d{2})'?)?$/u.exec(value);
  if (!parts) return value;
  const [, y, m, d, hour, minute, second, z, sign, zh, zm] = parts;
  const time = hour ? ' ' + hour + ':' + minute + (second ? ':' + second : '') : '';
  const zone = z || (sign ? sign + zh + ':' + zm : '');
  return y + '-' + m + '-' + d + time + zone;
}

export function pdfFormReading(item: PdfAnnotation) {
  const label = item.label || item.name;
  let value = item.displayValue ?? item.value ?? '[unset]';
  if (item.exportValue) value = (value.startsWith('[x] ') ? '[x] ' : '') + item.exportValue;
  else if (item.displayValue && item.value && item.value !== item.displayValue) value += ' (' + item.value + ')';
  else if (item.fieldType === 'Btn' && /^\[x\] (?:on|true|yes|1)$/iu.test(value)) value = '[x]';
  return label + ' = ' + value;
}

function rowsFor(structure: PdfStructure | undefined, group: string, pages: Iterable<PdfPageVisual>) {
  const locations = new Map<number, { anchor: Anchor; location?: string }>();
  for (const page of pages) {
    const visual = page.visual;
    if (!visual) continue;
    for (const anchor of visual.anchors ?? []) {
      if (structure?.annotations[anchor.annotation]?.page !== page.page) continue;
      locations.set(anchor.annotation, { anchor, location: relativePosition(anchor.box, visual) });
    }
  }
  const rows: Row[] = [], unique = new Map<string, Row | null>();
  for (const { item, index } of pdfFields(structure)) {
    if (fieldGroup(item) !== group) continue;
    const row: Row = { item, ordinal: index, ...locations.get(index) };
    rows.push(row);
    if (item.id) unique.set(item.id, unique.has(item.id) ? null : row);
  }
  if (group !== 'comments') return rows;
  for (const row of rows) {
    const parent = row.item.replyTo && unique.get(row.item.replyTo);
    if (!parent || parent === row) continue;
    let ancestor: Row | null | undefined = parent;
    for (let i = 0; i < 64 && ancestor && ancestor !== row; i++) {
      ancestor = ancestor.item.replyTo ? unique.get(ancestor.item.replyTo) : undefined;
    }
    if (ancestor) continue;
    parent.addressed = true;
    row.parent = parent;
  }
  // Place notes by page position, keeping local replies after their parent.
  const replies = new Map<Row, Row[]>(), top: Row[] = [];
  for (const row of rows) {
    if (!row.parent || row.parent.item.page !== row.item.page) top.push(row);
    else {
      const children = replies.get(row.parent) ?? [];
      children.push(row);
      replies.set(row.parent, children);
    }
  }
  const sorted: Row[] = [];
  const visit = (row: Row) => {
    sorted.push(row);
    for (const reply of replies.get(row) ?? []) visit(reply);
  };
  top.sort((a, b) => (a.item.page ?? 0) - (b.item.page ?? 0)
    || (a.anchor?.box[1] ?? Infinity) - (b.anchor?.box[1] ?? Infinity)
    || (a.anchor?.box[0] ?? Infinity) - (b.anchor?.box[0] ?? Infinity)
    || a.ordinal - b.ordinal);
  for (const row of top) visit(row);
  let ordinal = 0, page: number | undefined;
  for (const row of sorted) {
    if (row.item.page !== page) { page = row.item.page; ordinal = 0; }
    if (row.addressed) row.ordinal = ++ordinal;
  }
  return sorted;
}

const label = (row: Row) => (kinds.get(row.item.type) ?? row.item.type.toLowerCase())
  + (row.addressed ? ' ' + row.ordinal : '');

export function annotationReading(structure: PdfStructure | undefined, group: string,
  number: number | undefined, pages: Iterable<PdfPageVisual>): FieldEntry[] {
  const entries: FieldEntry[] = [], links = new Map<string, FieldEntry>();
  for (const row of rowsFor(structure, group, pages)) {
    const { item, anchor, location, parent } = row;
    if (number && item.page !== number) continue;
    const where = item.page ? 'page ' + item.page : 'document';
    const hidden = item.hidden ? ' [hidden]' : '';
    if (item.type === 'Link') {
      const target = item.uri ?? 'pages/' + item.destination;
      const name = item.contents || anchor?.excerpt;
      const content = (name && name !== target ? name + ' → ' : '') + target + hidden;
      const key = JSON.stringify([where, content]), prior = links.get(key);
      if (prior) {
        prior.occurrences = (prior.occurrences ?? 1) + 1;
        prior.prefix = '[' + where + ' ×' + prior.occurrences + '] ';
      } else {
        const entry = { prefix: '[' + where + '] ', content };
        links.set(key, entry);
        entries.push(entry);
      }
    } else if (item.type === 'Widget') {
      entries.push({ prefix: '[' + where + '] ', content: pdfFormReading(item) + hidden });
    } else {
      const ref = parent && (parent.item.page === item.page ? '' : parent.item.page ? 'page ' + parent.item.page + ' · ' : 'document · ') + label(parent);
      const role = item.replyTo ? (ref ? 'reply to ' + ref : 'reply · parent unresolved') : undefined;
      const content = [anchor?.excerpt && anchor.excerpt !== item.contents && JSON.stringify(anchor.excerpt),
        item.author, date(item.modified), item.contents].filter(Boolean).join(' · ');
      const head = [!number && where, !role || row.addressed || item.type !== 'Text' ? label(row) : '', role, location].filter(Boolean).join(' · ');
      entries.push({ prefix: (parent && parent.item.page === item.page ? '  ' : '') + '[' + head + ']' + hidden + (content ? ' ' : ''), content });
    }
  }
  return entries;
}
