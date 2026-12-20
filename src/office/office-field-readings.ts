import { formatIntervals, intervalsOf } from '../view/intervals.js';
import { timingLines } from '../pptx/pptx-timing-reading.js';
import { hasSlideRelations, relationLines } from './shape-reading.js';
import { wordHyperlinkAddress } from '../word/word-hyperlink.js';
import { commentHeader, storyAddress } from '../word/word-story-reading.js';
import { counted } from './shape-labels.js';
import { objectCaption, shortCaption } from './object-caption.js';
import type { DocumentConfig } from '../service-types.js';
import { fieldReading, type FieldEntry, type DocumentField } from '../document-fields.js';
import type { PptxStructure } from '../pptx/pptx-types.js';
import type { PublishedResource } from '../resource-types.js';
import type { WordObject } from '../word/word-types.js';
import { alert } from '../resource-projection-utils.js';
import { content, excluded, reading, record, type Context } from '../word/word-projection-core.js';

export function* wordBookmarks(ctx: Context) {
  const generated = new Set<string>();
  const proof = ctx.graph.originalFieldBindings;
  if (record(proof)) {
    for (const [items, key] of [[proof.bindings, 'bookmarkName'], [proof.rejected, 'name']] as const) {
      if (!Array.isArray(items)) continue;
      for (const item of items) if (record(item) && typeof item[key] === 'string') generated.add(item[key]);
    }
  }
  for (const story of ctx.graph.stories) {
    const bookmarks = story.attributes?.bookmarks;
    if (!Array.isArray(bookmarks)) continue;
    for (const item of bookmarks) {
      if (!record(item) || typeof item.name !== 'string' || !item.name || generated.has(item.name)) continue;
      yield { prefix: '[' + storyAddress(story.route) + '] ', content: item.name };
    }
  }
}

function anchorLabel(object: WordObject, ctx: Context) {
  if (object.kind !== 'link') return;
  let text = '';
  for (const id of object.childIds) {
    const child = ctx.objects.get(id);
    if (!child || excluded(child) || child.kind !== 'text' || child.attributes.fieldInstruction) continue;
    const rep = reading(child, ctx);
    if (rep) text += content(rep);
    if (text.length > 80) break;
  }
  return shortCaption(text.replace(/\s+/gu, ' ').trim(), 80) || undefined;
}

export function* wordLinks(ctx: Context) {
  for (const object of ctx.graph.objects) {
    const hyperlink = object.kind === 'field' && object.attributes.fieldType === 'HYPERLINK';
    if ((!hyperlink && object.kind !== 'link') || excluded(object)) continue;
    const { target, anchor } = object.attributes;
    const story = ctx.stories.get(object.storyId);
    const scope = !story || story.kind === 'body' ? 'body' : storyAddress(story.route);
    const label = anchorLabel(object, ctx);
    yield { id: label && label !== target ? scope + ' · ' + label : scope, target, anchor };
  }
  const legacy = ctx.graph.legacy as { fieldEvidence?: { entries?: import('../doc/doc-fields-types.js').DocFieldEntry[] } } | undefined;
  for (const entry of legacy?.fieldEvidence?.entries ?? []) {
    if (entry.fieldType !== 88 || entry.sourceKind !== 'saved-field' || entry.mappingStatus !== 'mapped'
      || !entry.resultSourceId || typeof entry.route !== 'string') continue;
    yield { id: entry.route, target: entry.hyperlink?.target, anchor: entry.hyperlink?.anchor };
  }
}

function linkLocations(ids: string[]) {
  const first = ids[0]!;
  if (ids.length === 1) return first;
  const fields = ids.map(id => /^binary\/fields\/([1-9]\d*)$/u.exec(id));
  if (fields.every(Boolean)) {
    const rest = formatIntervals(intervalsOf(fields.slice(1).map(match => Number(match![1]))));
    return `${first} · also fields ${rest}`;
  }
  const root = 'body · ';
  return ids.every(id => id.startsWith(root)) ? root + counted(ids.map(id => id.slice(root.length))).join(', ') : counted(ids).join(', ');
}

export function wordFields(ctx: Context, field: DocumentField | 'form' | 'bookmark', render: (roots: string[]) => string[]) {
  let unresolved = 0;
  function* entries(): Generator<FieldEntry> {
    if (field === 'comment') {
      for (const story of ctx.graph.stories) {
        if (story.kind !== 'comment') continue;
        const body = render(story.rootIds).join(' ');
        yield { prefix: commentHeader(story, true) + ' ', content: body };
      }
    } else if (field === 'bookmark') {
      yield* wordBookmarks(ctx);
    } else if (field === 'form') {
      for (const object of ctx.graph.objects) {
        if (object.kind !== 'content-control' || excluded(object)) continue;
        const control = record(object.attributes.control) ? object.attributes.control : {};
        const title = typeof control.alias === 'string' ? control.alias : undefined;
        const tag = typeof control.tag === 'string' ? control.tag : undefined;
        const type = typeof control.kind === 'string' && control.kind !== 'generic' ? control.kind : undefined;
        const label = title || objectCaption(tag) || type || 'form field';
        const current = render(object.childIds).join(' ').trim();
        const checked = typeof control.checked === 'boolean';
        const saved = checked ? (control.checked ? 'checked' : 'unchecked') : control.fullDate;
        const duplicate = checked && /^(?:\[[ xX]\]|[☑☒☐✓✔])$/u.test(current) || current === saved;
        const value = [saved, !duplicate && current].filter(Boolean).join(' · ');
        yield { prefix: '[' + label + '] ', content: value || '[empty]' };
      }
    } else {
      const byAddress = new Map<string, string[]>();
      for (const { id, target, anchor } of wordLinks(ctx)) {
        const address = wordHyperlinkAddress(target, anchor);
        if (!address) { unresolved++; continue; }
        const ids = byAddress.get(address);
        if (ids) ids.push(id);
        else byAddress.set(address, [id]);
      }
      for (const [address, ids] of byAddress) {
        yield { prefix: '[' + linkLocations(ids) + '] ', content: address, occurrences: ids.length };
      }
    }
  }
  const reading = fieldReading('Word ' + field + 's', entries(), { readMaxLineLength: ctx.width, maxArtifactBytes: ctx.maxBytes });
  if (unresolved) reading.alerts.push(alert('WORD_LINK_TARGET_UNRESOLVED',
    'Some hyperlink targets could not be verified from saved relationships or literal field instructions.',
    'warning', { count: unresolved }));
  return reading;
}

export function presentationFields(raw: PptxStructure, config: DocumentConfig, slide?: number) {
  const result: [string, PublishedResource][] = [];
  for (const page of Object.values(raw.pages ?? {})) {
    if (page.timing) result.push(['slides/' + page.page_no + '/timing.txt', {
      ...fieldReading('animation timing', timingLines(page.timing, config.readMaxLineLength), config), raw: page.timing,
    }]);
    if (!page.shapeGraph || !hasSlideRelations(page.shapeGraph)) continue;
    const graph = page.shapeGraph;
    result.push([`slides/${page.page_no}/relations.txt`, {
      ...fieldReading('shape connections', relationLines(graph, { width: config.readMaxLineLength, slide: page.page_no }), config), raw: graph,
    }]);
  }
  const comments = new Map<number, string[]>();
  for (const text of raw.texts ?? []) {
    if (text.label !== 'comment') continue;
    const page = text.prov?.[0]?.page_no;
    if (!page) continue;
    const values = comments.get(page) ?? [];
    values.push([text.author, text.created, text.text].filter(Boolean).join(' · '));
    comments.set(page, values);
  }
  for (const field of ['comments', 'links'] as const) {
    const all: FieldEntry[] = [];
    for (const page of Object.values(raw.pages ?? {})) {
      const n = page.page_no;
      const records = field === 'comments' ? comments.get(n) : page.links;
      if (!records?.length) continue;
      const entries = (field === 'links' ? counted(records) : records).map(content => ({ prefix: '[slide ' + n + '] ', content }));
      result.push(['slides/' + n + '/' + field + '.txt', fieldReading('slide ' + n + ' ' + field, entries, config)]);
      if (slide === undefined) for (const entry of entries) all.push(entry);
    }
    if (all.length) result.push([field + '.txt', fieldReading('presentation ' + field, all, config)]);
  }
  return result;
}

export function workbookFields(book: import('../grid-types.js').WorkbookIR, config: DocumentConfig) {
  const comments: FieldEntry[] = [], links: FieldEntry[] = [];
  for (const sheet of book.sheets) {
    for (const cell of sheet.cells ?? []) {
      const prefix = '[' + sheet.name + '!' + cell.address + '] ';
      for (const comment of cell.comments ?? []) {
        comments.push({ prefix, content: [comment.author, comment.text].filter(Boolean).join(': ') });
      }
      const target = cell.hyperlink?.target ?? cell.hyperlink?.location;
      if (typeof target === 'string' && target) links.push({ prefix, content: target });
    }
  }
  const resources: [string, PublishedResource][] = [];
  if (comments.length) resources.push(['comments.txt', fieldReading('worksheet comments', comments, config)]);
  if (links.length) resources.push(['links.txt', fieldReading('worksheet links', links, config)]);
  return resources;
}
