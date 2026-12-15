import { originalDocParagraphKey, type DocAnchoredSymbol, type DocSymbolParagraph } from '../doc/doc-binary-symbol-anchors.js';
import type { BuildObject, WordGraphBuilder } from './word-graph-builder.js';

interface TargetParagraph {
  runs: { object: BuildObject; start: number; end: number }[];
  leading: number;
}

export function bindOriginalWordSymbols(builder: WordGraphBuilder, paragraphs: readonly DocSymbolParagraph[] | undefined):
  ReadonlyMap<BuildObject, ReadonlyMap<number, DocAnchoredSymbol>> {
  const bound = new Map<BuildObject, Map<number, DocAnchoredSymbol>>();
  if (builder.origin !== 'normalized' || !paragraphs?.length) return bound;
  const anchors = new Map(paragraphs.map(paragraph => [paragraph.paragraphHash, paragraph]));
  const body = builder.stories.find(story => story.kind === 'body');
  const targets = new Map<string, TargetParagraph | null>();
  for (const paragraph of builder.objects) {
    if (paragraph.kind !== 'paragraph' || paragraph.storyId !== body?.id || paragraph.attributes.excludedFromDefault) continue;
    const runs: TargetParagraph['runs'] = [];
    let text = '', valid = true;
    for (const id of paragraph.childIds) {
      const object = builder.byId.get(id);
      if (!object || object.kind !== 'text' || object.attributes.excludedFromDefault || typeof object.attributes.text !== 'string'
        || object.attributes.text.length > 4096 - text.length) {
        valid = false;
        break;
      }
      const start = text.length;
      text += object.attributes.text;
      runs.push({ object, start, end: text.length });
    }
    const key = valid ? originalDocParagraphKey(text) : undefined;
    if (key && anchors.has(key.paragraphHash)) {
      targets.set(key.paragraphHash, targets.has(key.paragraphHash) ? null : { runs, leading: key.leading });
    }
  }
  for (const [hash, target] of targets) {
    if (!target) continue;
    const { runs, leading } = target;
    let index = 0;
    for (const source of anchors.get(hash)!.symbols) {
      const offset = source.offset + leading;
      while (runs[index] && runs[index]!.end <= offset) index++;
      const run = runs[index];
      if (!run || (run.object.attributes.text as string).codePointAt(offset - run.start) !== source.code) continue;
      const matches = bound.get(run.object) ?? new Map<number, DocAnchoredSymbol>();
      matches.set(offset - run.start, source);
      bound.set(run.object, matches);
    }
  }
  return bound;
}
