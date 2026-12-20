import { record, type Context, type Segment, type WordProjectedBlock } from './word-projection-core.js';
import { internalBookmark } from './word-bookmarks.js';

function styleOf(block: WordProjectedBlock) {
  const { style } = block.object.attributes;
  return record(style) ? [style.styleName, style.styleId].map(s => String(s ?? '')) : [];
}

// A stored Word contents field can be stale. Preserve its authors' labels
// in order, with the declared TOC levels. The destinations are resolved
// independently against the projected body when links.txt is opened.
export function contentsRows(blocks: WordProjectedBlock[], start: number, ctx: Context) {
  const title = blocks[start];
  if (ctx.options.review || !title || title.kind !== 'paragraph'
    || !styleOf(title).some(name => /^toc\s*heading$/iu.test(name)) || !title.parts.some(p => p.text.trim())) return;
  const entries: { id: string; level: number; parts: Segment[] }[] = [];
  const decorations = new Set<string>(), fields = new Set<string>();
  for (let i = start + 1; i < blocks.length; i++) {
    const block = blocks[i]!;
    if (block.kind !== 'paragraph') return;
    if (!block.parts.some(part => part.text.trim())) continue;
    const level = styleOf(block).map(name => /^toc\s*([1-9])$/iu.exec(name)?.[1]).find(Boolean);
    if (!level) return;
    for (const part of block.parts) {
      if (!part.text.trim()) continue;
      if (part.generated || part.tableBlock || part.resourceLink || part.math || part.script) return;
      let link = false, contents = false;
      for (const id of part.ids) {
        const owner = ctx.objects.get(id);
        if (owner?.kind === 'link' && !owner.attributes.target && typeof owner.attributes.anchor === 'string'
          && internalBookmark(owner.attributes.anchor)) link = true;
        if (owner?.kind === 'field' && owner.attributes.fieldType === 'TOC' && owner.attributes.resultStatus === 'saved') {
          fields.add(id);
          contents = true;
        }
      }
      if (!link || !contents) return;
      decorations.add(JSON.stringify(part.decorations ?? []));
    }
    entries.push({ id: block.object.sourceId, level: Number(level), parts: block.parts });
  }
  if (entries.length < 2 || fields.size !== 1) return;
  const first = entries[0]!.parts.find(part => part.text.trim())!;
  const plain = decorations.size === 1 && first.decorations?.some(d => d.kind === 'underline')
    && first.decorations.every(d => d.kind === 'color' || d.kind === 'underline');
  title.parts.push({ text: ctx.portable ? ' [saved entries]' : ' [saved entries · links.txt]', ids: [title.object.sourceId], generated: true });
  if (ctx.portable) return;
  for (const { parts, level, id } of entries) {
    if (plain) for (const part of parts) {
      if (part.text.trim() || decorations.has(JSON.stringify(part.decorations ?? []))) delete part.decorations;
    }
    parts.unshift({ text: '  '.repeat(level - 1) + '- ', structural: 'list', ids: [id], generated: true });
  }
}
