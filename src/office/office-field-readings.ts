import { formatIntervals, intervalsOf } from '../view/intervals.js';
import { timingLines } from '../pptx/pptx-timing-reading.js';
import { relationLines } from './shape-reading.js';
import { wordHyperlinkAddress } from '../word/word-hyperlink.js';
import { wordStoryPath } from '../word/word-routes.js';
import type { DocumentConfig } from '../service-types.js';
import { fieldReading, type FieldEntry, type DocumentField } from '../document-fields.js';
import type { PptxStructure } from '../pptx/pptx-types.js';
import type { PublishedResource } from '../resource-types.js';
import type { WordStory } from '../word/word-types.js';
import { alert } from '../resource-projection-utils.js';
import { excluded, record, type Context } from '../word/word-projection-core.js';

export function commentHeader(story: WordStory) {
  const meta: string[] = [];
  const id = story.attributes?.noteId;
  if (id !== undefined && id !== null) meta.push(`comment ${id}`);
  if (typeof story.attributes?.author === 'string' && story.attributes.author) meta.push(`by ${story.attributes.author}`);
  if (typeof story.attributes?.date === 'string' && story.attributes.date) meta.push(story.attributes.date);
  if (typeof story.attributes?.parentCommentRoute === 'string') meta.push(`reply to ${wordStoryPath(story.attributes.parentCommentRoute)}reading.txt`);
  if (story.attributes?.resolved === true) meta.push('[resolved]');
  const replies = Array.isArray(story.attributes?.replyRoutes) ? story.attributes.replyRoutes as string[] : [];
  if (replies.length) meta.push(`replies: ${replies.map(r => `${wordStoryPath(r)}reading.txt`).join(', ')}`);
  return meta.length ? '[' + meta.join(' | ') + ']' : '';
}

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
      yield { prefix: '[' + wordStoryPath(story.route) + 'reading.txt] ', content: item.name };
    }
  }
}

export function* wordLinks(ctx: Context) {
  for (const object of ctx.graph.objects) {
    const hyperlink = object.kind === 'field' && object.attributes.fieldType === 'HYPERLINK';
    if ((!hyperlink && object.kind !== 'link') || excluded(object)) continue;
    const { target, anchor } = object.attributes;
    yield { id: object.sourceId, target, anchor };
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
  return ids.join(', ');
}

export function wordFields(ctx: Context, field: DocumentField | 'form' | 'bookmark', render: (roots: string[]) => string[]) {
  let unresolved = 0;
  function* entries(): Generator<FieldEntry> {
    if (field === 'comment') {
      for (const story of ctx.graph.stories) {
        if (story.kind !== 'comment') continue;
        const body = render(story.rootIds).join(' ');
        yield { prefix: '[' + wordStoryPath(story.route) + 'reading.txt] ', content: [commentHeader(story), body].filter(Boolean).join(' ') };
      }
    } else if (field === 'bookmark') {
      yield* wordBookmarks(ctx);
    } else if (field === 'form') {
      for (const object of ctx.graph.objects) {
        if (object.kind !== 'content-control' || excluded(object)) continue;
        const control = record(object.attributes.control) ? object.attributes.control : {};
        const label = [control.alias, control.tag, control.kind].filter(Boolean).join(' · ') || object.sourceId;
        const value = [typeof control.checked === 'boolean' ? (control.checked ? 'checked' : 'unchecked') : control.fullDate,
          render(object.childIds).join(' ')].filter(Boolean).join(' · ');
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
      ...fieldReading('animation timing', timingLines(page.timing), config), raw: page.timing,
    }]);
    if (!page.shapeGraph) continue;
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
      const entries = records.map(content => ({ prefix: '[slide ' + n + '] ', content }));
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
