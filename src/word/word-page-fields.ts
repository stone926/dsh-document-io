import type { Context, Segment } from './word-projection-core.js';
import type { WordObject, WordStory } from './word-types.js';

const names = new Map([
  ['PAGE', 'page number'], ['NUMPAGES', 'page count'], ['SECTIONPAGES', 'section page count'],
]);

export function pageFieldName(type: unknown) {
  return typeof type === 'string' ? names.get(type) : undefined;
}

export function headerOrFooter(story: WordStory | undefined, ctx: Context) {
  if (story?.kind === 'textbox' && typeof story.attributes?.anchorId === 'string') {
    const owner = ctx.objects.get(story.attributes.anchorId);
    if (owner?.attributes.storyRef !== story.id || owner.attributes.excludedFromDefault) return;
    story = ctx.stories.get(owner.storyId);
  }
  return story?.kind === 'header' || story?.kind === 'footer' ? story : undefined;
}

// A header or footer is read once per story, even when it appears on
// multiple pages. Identify pagination values stored by the authoring app.
export function savedPagination(paragraph: WordObject, segments: Segment[], ctx: Context) {
  if (ctx.options.review || !headerOrFooter(ctx.stories.get(paragraph.storyId), ctx)) return;
  const fields = new Set<string>();
  for (const part of segments) {
    if (part.generated || !part.text.trim()) continue;
    for (const id of part.ids) {
      const owner = ctx.objects.get(id);
      if (!owner || owner.storyId !== paragraph.storyId) continue;
      const attr = owner.attributes;
      const field = owner.kind === 'field' && attr.resultStatus === 'saved' ? attr.fieldType : attr.savedPageField;
      const name = pageFieldName(field);
      if (name) fields.add(name);
    }
  }
  if (!fields.size) return;
  const space = /^\s/u.test(segments[0]?.text ?? '') ? '' : ' ';
  return { text: '[saved ' + [...fields].join(' / ') + ']' + space,
    ids: [paragraph.sourceId], generated: true, structural: 'pagination' as const };
}
