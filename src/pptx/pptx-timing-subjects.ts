import type { OoxmlDiagramOutline } from '../office/ooxml-diagrams.js';
import type { XmlNode } from '../word/word-xml.js';
import { descendants, DGM, get, xmlInteger } from './pptx-xml.js';
import { objectCaption, shortCaption } from '../office/object-caption.js';
import type { SlideTiming, TimingSubject } from './pptx-timing.js';
import type { PptxPage, PptxStructure } from './pptx-types.js';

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
    labels.set(point.id, labels.has(point.id) ? null : shortCaption(point.text, 80));
  }
  const caption = shortCaption(outline.points.slice(0, 3).map(p => shortCaption(p.text, 80)).join(' / ')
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
      parts[id] = shortCaption(rows.map(row => row.text).join(' / '), 80);
    }
  }
  for (const [id, label] of labels) if (label && !parts[id]) parts[id] = label;
  return { caption, parts };
}

// Bind a target inside its own slide, using the text the reader sees. A
// source ID can be reused by another slide or by multiple shapes in one.
export function timingSubjects(timing: SlideTiming, page: PptxPage, structure: PptxStructure, diagrams?: ReadonlyMap<number, DiagramSubjects>) {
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
  for (const item of page.inventory?.shapes ?? []) {
    const key = String(item.id);
    const hidden = item.hidden || item.parent && parents.has(item.parent);
    if (hidden) parents.add(item.order);
    if (!used.has(key)) continue;
    if (subjects[key]) {
      subjects[key] = { unresolved: true };
      continue;
    }
    const subject: TimingSubject = { kind: kinds.get(item.kind) ?? 'object' };
    const diagram = diagrams?.get(item.id);
    if (hidden) subject.hidden = true;
    else if (diagram) {
      subject.kind = 'diagram';
      subject.label = diagram.caption;
      const ids = parts.get(key);
      if (ids) subject.parts = Object.fromEntries(Object.entries(diagram.parts).filter(([id]) => ids.has(id)));
    }
    if (item.bounds && page.size) {
      const { width, height } = page.size;
      const x = (item.bounds[0] + item.bounds[2]) / (2 * width), y = (item.bounds[1] + item.bounds[3]) / (2 * height);
      if (x >= 0 && y >= 0 && x <= 1 && y <= 1) subject.position = [y < 1/3 ? 'top' : y > 2/3 ? 'bottom' : '',
        x < 1/3 ? 'left' : x > 2/3 ? 'right' : ''].filter(Boolean).join(' ') || 'center';
    }
    subjects[key] = subject;
  }
  const locate = (source?: string) => {
    // The OLE placement path in a binary slide uses /shape-, while the
    // regular text and picture shapes use #shape-.
    const match = source?.startsWith(page.sourcePart) && /^[#/]shape-(\d+)(?:\/|$)/u.exec(source.slice(page.sourcePart.length));
    const key = match && match[1];
    const subject = key && subjects[key];
    if (subject && !subject.hidden && !subject.unresolved) return subject;
  };
  for (const item of structure.texts) {
    const subject = locate(item.sourceObject);
    if (!subject) continue;
    if (item.content_layer === 'hidden') { subject.hidden = true; continue; }
    if (item.content_layer !== 'body') continue;
    if (item.media) {
      subject.mediaRoute = item.media.route;
      subject.kind = item.media.kind;
      continue;
    }
    if (item.generated || item.diagram) continue;
    const text = (item.readingText ?? item.text).replace(/\s+/gu, ' ').trim();
    if (!text) continue;
    const paragraph = sections.size && item.label !== 'title' && item.sourceObject?.match(/#shape-(\d+)\/paragraph-(\d+)$/u);
    if (paragraph && sections.has(paragraph[1]!)) {
      const number = Number(paragraph[2]);
      const byNumber = subject.paragraphs ??= {};
      byNumber[number] = Object.hasOwn(byNumber, number) ? '' : shortCaption(text, 80);
    }
    if (!subject.label) subject.label = shortCaption(text, 80);
    else if (!subject.label.endsWith('…')) subject.label = shortCaption(subject.label + ' …', 80);
  }
  for (const item of structure.pictures) {
    const subject = locate(item.sourceObject);
    if (!subject || subject.mediaRoute || subject.label || item.content_layer !== 'body') continue;
    subject.name = objectCaption(item.title, item.description, item.shapeName);
    subject.kind = item.equationPreview ? 'equation' : 'picture';
  }
  for (const item of structure.tables) {
    const subject = locate(item.sourceObject);
    if (!subject) continue;
    subject.kind = item.chart ? 'chart' : 'table';
    subject.label = item.chart?.title || undefined;
  }
  timing.subjects = subjects;
}
