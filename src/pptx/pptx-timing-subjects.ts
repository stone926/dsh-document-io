import { bindDiagramTiming } from './pptx-timing-graphs.js';
import { putPictureInGap } from './pptx-picture-gaps.js';
import { inkSubjects } from './pptx-timing-ink.js';
import { relativePosition } from '../office/office-reading-order.js';
import type { OoxmlDiagramOutline } from '../office/ooxml-diagrams.js';
import type { XmlNode } from '../word/word-xml.js';
import { descendants, DGM, get, xmlInteger } from './pptx-xml.js';
import { formulaCaption } from '../office/formula-reading.js';
import { objectCaption } from '../office/object-caption.js';
import type { SlideTiming, TimingSubject } from './pptx-timing.js';
import type { PptxPage, PptxStructure } from './pptx-types.js';

function targetText(item: { text: string; readingText?: string; alignedColumns?: import('../grid-types.js').AlignedColumns;
  prose?: import('../grid-types.js').SlideProse }) {
  const gap = item.prose?.pictureGap;
  if (gap) return putPictureInGap(item.text, gap, '[figure ' + gap.ordinal + ']');
  const pair = item.alignedColumns;
  const text = pair ? pair.heading ? pair.cells.join(' / ') : pair.cells[0]! : item.readingText ?? item.text;
  return text.replace(/\s+/gu, ' ').trim();
}

const kinds = new Map([['sp', 'shape'], ['graphicFrame', 'frame'], ['pic', 'picture'],
  ['ole', 'object'], ['grpSp', 'group'], ['cxnSp', 'connector'], ['tableGroup', 'table']]);

export interface DiagramSubjects { caption?: string; parts: Record<string, string> }

/** Animated SmartArt references presentation points. Several data points
 * can contribute to one caption, in destOrd order (e.g. a bullet list). */
export function diagramSubjects(outline: OoxmlDiagramOutline, root?: XmlNode): DiagramSubjects {
  const parts = Object.create(null) as Record<string, string>;
  const labels = new Map<string, string | null>();
  for (const point of outline.points) {
    if (!point.id) continue;
    labels.set(point.id, labels.has(point.id) ? null : formulaCaption(point.text, 80));
  }
  const caption = formulaCaption(outline.points.slice(0, 3).map(p => formulaCaption(p.text, 80)).join(' / ')
    + (outline.points.length > 3 ? ' …' : ''), 80);
  if (outline.truncated || outline.uncertainOrder) return { caption, parts };
  if (root && outline.source !== 'drawing-fallback') {
    const groups = new Map<string, { text?: string | null; order: number }[]>();
    for (const link of descendants(root, DGM, 'cxn')) {
      if (get(link, 'type') !== 'presOf') continue;
      const source = get(link, 'srcId'), dest = get(link, 'destId');
      if (!source || !dest) continue;
      const rows = groups.get(dest) ?? [];
      rows.push({ text: labels.get(source), order: xmlInteger(get(link, 'destOrd')) ?? 0 });
      groups.set(dest, rows);
    }
    for (const [id, rows] of groups) {
      rows.sort((a, b) => a.order - b.order);
      if (rows.some((row, i) => !row.text || row.order < 0 || i && rows[i - 1]!.order === row.order)) continue;
      parts[id] = formulaCaption(rows.map(row => row.text).join(' / '), 80);
    }
  }
  for (const [id, label] of labels) if (label && !parts[id]) parts[id] = label;
  return { caption, parts };
}

// Bind a target inside its own slide, using the text the reader sees. A
// source ID can be reused by another slide or by multiple shapes in one.
export function timingSubjects(timing: SlideTiming, page: PptxPage, structure: PptxStructure, diagrams?: ReadonlyMap<number, DiagramSubjects>, width = 2000) {
  const used = new Set<string>(), sections = new Set<string>();
  const parts = new Map<string, Set<string>>();
  for (const node of timing.nodes) {
    if (node.target) {
      used.add(node.target);
      if (node.paragraphs) sections.add(node.target);
      if (node.diagramPart) {
        const ids = parts.get(node.target) ?? new Set<string>();
        ids.add(node.diagramPart);
        parts.set(node.target, ids);
      }
    }
    for (const trigger of node.conditions ?? []) if (trigger.shape) used.add(trigger.shape);
  }
  const subjects = Object.create(null) as Record<string, TimingSubject>;
  const parents = new Set<number>();
  const shapes = page.inventory?.shapes ?? [];
  const orders = new Map<string, number>();
  const braces = new Map(page.layoutBraces?.map(brace => [brace.shapeId, brace]));
  for (const item of shapes) {
    const key = String(item.id);
    const hidden = item.hidden || item.parent && parents.has(item.parent);
    if (hidden) parents.add(item.order);
    orders.set(key, hidden || orders.has(key) ? 0 : item.order);
    if (!used.has(key)) continue;
    if (subjects[key]) {
      subjects[key] = { unresolved: true };
      continue;
    }
    const brace = braces.get(item.id);
    const subject: TimingSubject = { kind: brace ? (brace.openRight ? 'left ' : 'right ') + brace.kind
      : kinds.get(item.kind) ?? 'object' };
    const diagram = diagrams?.get(item.id);
    if (hidden) subject.hidden = true;
    else if (diagram) {
      subject.kind = 'diagram';
      subject.label = diagram.caption;
      const ids = parts.get(key);
      if (ids) subject.parts = Object.fromEntries(Object.entries(diagram.parts).filter(([id]) => ids.has(id)));
    }
    if (item.bounds && page.size) {
      const [l, t, r, b] = item.bounds;
      subject.position = relativePosition(item.bounds, page.size);
      if (subject.position) subject.point = 'x' + Math.round((l + r) * 50 / page.size.width) + '%, y' + Math.round((t + b) * 50 / page.size.height) + '%';
    }
    subjects[key] = subject;
  }
  const groups = new Map<TimingSubject, Set<string>>();
  const sourceKey = (source?: string) => {
    // The OLE placement path in a binary slide uses /shape-, while the
    // regular text and picture shapes use #shape-.
    const match = source?.startsWith(page.sourcePart) && /^[#/]shape-(\d+)(?:\/|$)/u.exec(source.slice(page.sourcePart.length));
    return match && match[1];
  };
  const locate = (source?: string) => {
    const key = sourceKey(source);
    const subject = key && subjects[key];
    if (subject && !subject.hidden && !subject.unresolved) return subject;
  };
  for (const item of structure.texts) {
    const source = item.placedShape ?? item.sourceObject;
    const subject = locate(source);
    if (item.content_layer === 'body' && !item.generated && !item.diagram) {
      const key = sourceKey(source);
      const order = key && orders.get(key);
      let index = order ? shapes[order - 1]?.parent : undefined;
      // Parent orders always precede their children. Collect only visible
      // captions for explicitly targeted groups, including nested ones.
      for (let depth = 0; index && depth < 64; depth++) {
        const group = shapes[index - 1];
        if (!group || group.order !== index || group.hidden) break;
        const owner = subjects[String(group.id)];
        if (owner?.kind === 'group' && !owner.hidden && !owner.unresolved) {
          const captions = groups.get(owner) ?? new Set();
          if (captions.size < 4) captions.add(formulaCaption(targetText(item), 80));
          groups.set(owner, captions);
        }
        if (!group.parent || group.parent >= index) break;
        index = group.parent;
      }
    }
    if (!subject) continue;
    if (item.content_layer === 'hidden') { subject.hidden = true; continue; }
    if (item.content_layer !== 'body') continue;
    if (item.media) {
      subject.mediaRoute = item.media.route;
      if (item.media.caption) subject.label = item.media.caption.text;
      subject.kind = item.media.kind;
      continue;
    }
    if (item.generated || item.diagram) continue;
    const text = targetText(item);
    if (!text) continue;
    const paragraph = sections.size && item.label !== 'title' && item.sourceObject?.match(/#shape-(\d+)\/paragraph-(\d+)$/u);
    if (paragraph && sections.has(paragraph[1]!)) {
      const number = Number(paragraph[2]);
      const byNumber = subject.paragraphs ??= {};
      byNumber[number] = Object.hasOwn(byNumber, number) ? '' : formulaCaption(text, 80);
    }
    if (!subject.label) subject.label = formulaCaption(text, 80);
    else if (!subject.label.endsWith('…')) subject.label = formulaCaption(subject.label + ' …', 80);
  }
  const ink = new Map<number, number>();
  for (const item of structure.pictures) {
    if (item.ink && item.content_layer === 'body') {
      const key = sourceKey(item.sourceObject);
      const order = key && orders.get(key);
      if (order) ink.set(order, item.ink.traces);
    }
    const subject = locate(item.sourceObject);
    if (!subject || subject.mediaRoute || subject.label || item.content_layer !== 'body') continue;
    subject.name = objectCaption(item.title, item.description, item.shapeName);
    subject.kind = item.equationPreview ? 'equation' : 'picture';
    if (!item.equationPreview && !item.ink && item.sourceOrdinal) subject.resource = 'figure ' + item.sourceOrdinal;
  }
  if (ink.size) inkSubjects(shapes, subjects, ink);
  for (const item of structure.tables) {
    const subject = locate(item.sourceObject);
    if (!subject) continue;
    subject.kind = item.chart ? 'chart' : 'table';
    if (item.sourceOrdinal) subject.resource = 'table ' + item.sourceOrdinal;
    subject.label = item.chart?.title || undefined;
  }
  for (const [subject, captions] of groups) {
    const names = [...captions].filter(name => name && !(/^\$[^$]+\$$/u.test(name)
      && [...captions].some(other => other !== name && other.includes(name))));
    if (names.length) subject.label ??= formulaCaption(names.slice(0, 3).join(' / ') + (names.length > 3 ? ' …' : ''), 80);
  }
  for (const mark of page.outlines ?? []) {
    if (mark.pictureFrame) continue;
    const subject = subjects[mark.id];
    if (!subject || subject.unresolved || subject.hidden || subject.label) continue;
    const target = mark.over;
    if (target?.figure) subject.line = mark.name + ' · figure ' + target.figure + ' (' + target.position + ')';
    else subject.kind = mark.name;
  }
  for (const table of structure.tables) for (const { sourceObject, outline } of table.visualOverlays ?? []) {
    const subject = locate(sourceObject);
    if (!subject || !outline || !table.sourceOrdinal) continue;
    const area = outline.address ? ' ' + outline.address : '';
    subject.line = outline.name + ' · table ' + table.sourceOrdinal + area + ' (' + outline.position + ')';
  }
  bindDiagramTiming(timing, page, subjects, width, locate);
  timing.subjects = subjects;
}
