import type { DocumentConfig } from '../service-types.js';
import { fieldReading, type FieldEntry, type DocumentField } from '../document-fields.js';
import type { PptxStructure } from '../pptx/pptx-types.js';
import type { PublishedResource } from '../resource-types.js';
import type { WordStory } from '../word/word-types.js';
import { alert } from '../resource-projection-utils.js';
import { excluded, type Context } from '../word/word-projection-core.js';

export function commentHeader(story: WordStory) {
  const meta: string[] = [];
  const id = story.attributes?.noteId;
  if (id !== undefined && id !== null) meta.push(`comment ${id}`);
  if (typeof story.attributes?.author === 'string' && story.attributes.author) meta.push(`by ${story.attributes.author}`);
  if (typeof story.attributes?.date === 'string' && story.attributes.date) meta.push(story.attributes.date);
  if (typeof story.attributes?.parentCommentRoute === 'string') meta.push(`reply to ${story.attributes.parentCommentRoute}/reading.txt`);
  if (story.attributes?.resolved === true) meta.push('[resolved]');
  const replies = Array.isArray(story.attributes?.replyRoutes) ? story.attributes.replyRoutes as string[] : [];
  if (replies.length) meta.push(`replies: ${replies.map(r => `${r}/reading.txt`).join(', ')}`);
  return meta.length ? '[' + meta.join(' | ') + ']' : '';
}

export function wordFields(ctx: Context, field: DocumentField, render: (roots: string[]) => string[]) {
  let unresolved = 0;
  function* entries(): Generator<FieldEntry> {
    if (field === 'comment') {
      for (const story of ctx.graph.stories) {
        if (story.kind !== 'comment') continue;
        const body = render(story.rootIds).join(' ');
        yield { prefix: '[' + story.route + '/reading.txt] ', content: [commentHeader(story), body].filter(Boolean).join(' ') };
      }
    } else {
      for (const object of ctx.graph.objects) {
        const hyperlink = object.kind === 'field' && object.attributes.fieldType === 'HYPERLINK';
        if ((!hyperlink && object.kind !== 'link') || excluded(object)) continue;
        const { target, anchor } = object.attributes;
        const address = (typeof target === 'string' ? target : '') + (typeof anchor === 'string' && anchor ? '#' + anchor : '');
        if (address) yield { prefix: '[' + object.route + '/data.json] ', content: address };
        else unresolved++;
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
