import { excluded, paragraphSemantics, record, type Context } from './word-projection-core.js';
import { storyAddress } from './word-story-reading.js';
import type { WordObject } from './word-types.js';

export type BookmarkLocator = (paragraphs: Set<string>) => Map<string, number>;

// Match application-generated names as whole tokens. An underscore by
// itself is common in readable chapter anchors.
export const internalBookmark = (name: string) => /^(?:_GoBack|_(?:Hlk|Toc|Ref)\d+|OLE_LINK\d+|_[a-f\d]{24,64})$/iu.test(name);

interface Mark { name: string; address: string; paragraph?: string; hidden: boolean }

function* bookmarks(ctx: Context): Generator<Mark> {
  const generated = new Set<string>();
  const proof = ctx.graph.originalFieldBindings;
  if (record(proof)) {
    for (const [items, key] of [[proof.bindings, 'bookmarkName'], [proof.rejected, 'name']] as const) {
      if (!Array.isArray(items)) continue;
      for (const item of items) if (record(item) && typeof item[key] === 'string') generated.add(item[key]);
    }
  }
  for (const story of ctx.graph.stories) {
    const list = story.attributes?.bookmarks;
    if (!Array.isArray(list)) continue;
    for (const item of list) {
      if (!record(item) || typeof item.name !== 'string' || !item.name || generated.has(item.name)) continue;
      const parent = typeof item.paragraphId === 'string' && ctx.objects.get(item.paragraphId);
      const hidden = item.excluded || story.attributes?.excludedFromDefault || story.attributes?.excluded || parent && excluded(parent);
      const paragraph = !hidden && story.kind === 'body' && parent && parent.storyId === story.id && parent.kind === 'paragraph'
        ? parent.sourceId : undefined;
      yield { name: item.name, address: storyAddress(story.route), paragraph, hidden: !!hidden };
    }
  }
}

function positions(marks: Mark[], locate: BookmarkLocator) {
  const lines = locate(new Set(marks.flatMap(m => m.paragraph ? [m.paragraph] : [])));
  return (mark: Mark) => {
    const line = mark.paragraph && lines.get(mark.paragraph);
    return line ? mark.address + ' · line ' + line : undefined;
  };
}

// The index asks only whether an entry exists. Compute body positions
// lazily for the bookmark and local hyperlink readings themselves.
function* visibleBookmarks(ctx: Context) {
  for (const mark of bookmarks(ctx)) if (!mark.hidden && !internalBookmark(mark.name)) yield mark;
}

export function hasUserBookmarks(ctx: Context) {
  return !visibleBookmarks(ctx).next().done;
}

export function* wordBookmarks(ctx: Context, locate: BookmarkLocator) {
  const visible = [...visibleBookmarks(ctx)];
  if (!visible.length) return;
  const position = positions(visible, locate);
  for (const mark of visible) yield { prefix: '[' + (position(mark) ?? mark.address) + '] ', content: mark.name };
}

export function bookmarkTargets(ctx: Context, locate: BookmarkLocator) {
  const marks = [...bookmarks(ctx)].filter(mark => internalBookmark(mark.name));
  const targets = new Map<string, { address: string; heading?: WordObject } | undefined>();
  const position = positions(marks, locate);
  for (const mark of marks) {
    const address = position(mark);
    const paragraph = mark.paragraph && ctx.objects.get(mark.paragraph);
    const heading = paragraph && paragraphSemantics(paragraph).heading ? paragraph : undefined;
    targets.set(mark.name, targets.has(mark.name) || !address ? undefined : { address, heading });
  }
  return targets;
}
