import type { WordStyle } from './word-context.js';
import { contentBearing, isWordMarker, visibleControls, type WordGraphBuilder } from './word-graph-builder.js';
import { isWord } from './word-package.js';
import { singlePlainWordLine, wordParagraphSemantics, wordRunDecorations, wordRunScript } from './word-projector.js';
import { needsWordTextDecoding } from './word-symbols.js';
import type { XmlNode } from './word-xml.js';

const plainStyles = new WeakMap<WordStyle, boolean>();

function plainStyle(style: WordStyle): boolean {
  let plain = plainStyles.get(style);
  if (plain === undefined) {
    plain = !style.hidden && !style.webHidden && !wordRunScript(style) && !wordRunDecorations(style).length;
    plainStyles.set(style, plain);
  }
  return plain;
}

function plainProperties(node: XmlNode): boolean {
  return !node.children.some(child => contentBearing(child));
}

export function readPlainWordParagraph(node: XmlNode, builder: WordGraphBuilder, width: number):
  { line: string; texts: number; hasText: boolean } | undefined {
  if (!isWord(node, 'p') || builder.unsupportedMustUnderstand(node)) return undefined;
  const paragraph = builder.context.paragraph(node, undefined);
  if (!paragraph || paragraph[1].length || wordParagraphSemantics({ style: paragraph[0] }).heading) return undefined;
  let text = '', texts = 0;
  for (const child of node.children) {
    if (builder.unsupportedMustUnderstand(child)) return undefined;
    if (isWordMarker(child)) continue;
    if (isWord(child, 'pPr')) {
      if (plainProperties(child)) continue;
      return undefined;
    }
    if (!isWord(child, 'r')) return undefined;
    const [style, issues] = builder.context.run(child, paragraph[0]);
    if (issues.length || !plainStyle(style)) return undefined;
    for (const item of child.children) {
      if (builder.unsupportedMustUnderstand(item)) return undefined;
      if ((isWord(item, 'rPr') && plainProperties(item)) || isWordMarker(item)) continue;
      if (!isWord(item, 't') || needsWordTextDecoding(item.text, style)) return undefined;
      text += item.text;
      texts++;
    }
  }
  const line = text === visibleControls(text) ? singlePlainWordLine(text, width) : undefined;
  return line === undefined ? undefined : { line, texts, hasText: !!text.trim() };
}
