import displayWidth from 'string-width';
import { highlightTag } from '../office/office-highlights.js';
import { html, type Decoration, type Segment } from './word-projection-core.js';

export const wordClosing = /^[，。；：？！、）】》〉」』”’.,;:!?)\]]/u;

export function paintsWordWhitespace(decoration: Decoration): boolean {
  return decoration.kind === 'underline' && decoration.style !== 'words'
    || decoration.kind === 'highlight' || decoration.kind === 'strike';
}

function hasInlineContent(part: Segment): boolean {
  return /\S/u.test(part.text) || Boolean(part.resourceLink || part.tableBlock);
}

export function wordSegmentVisible(part: Segment): boolean {
  return hasInlineContent(part) || part.text.includes('\u3000')
    || Boolean(part.text && part.decorations?.some(paintsWordWhitespace));
}

// Decide from the generated boundaries, never from the text of a run.
// Whitespace and structural prefixes do not establish a foreground color.
export function uniformTextColor(groups: Iterable<readonly Segment[]>) {
  let value: string | undefined;
  for (const group of groups) {
    let active: string | undefined;
    for (const part of group) {
      const tag = part.decorationTag;
      if (tag) {
        if (tag.kind === 'color') active = tag.closing ? undefined : tag.style;
        continue;
      }
      if (part.resourceLink || part.tableBlock || part.diagram || part.inlineMarker) return;
      if (part.structural || !part.text.trim()) continue;
      if (!active || value && value !== active || part.generated && !part.scriptGroup) return;
      value = active;
    }
  }
  return value;
}

export const withoutColor = (part: Segment) => part.decorationTag?.kind !== 'color';

function decorationBoundary(decoration: Decoration, closing: boolean, ids: string[], preserveWhitespace: boolean): Segment {
  const tag = decoration.kind === 'underline' ? 'u'
    : decoration.kind === 'strike' ? 's'
    : decoration.kind === 'highlight' ? 'mark'
    : decoration.kind === 'bold' ? 'strong'
    : decoration.kind === 'italic' ? 'em'
    : 'span';
  const attribute = decoration.kind === 'emphasis' ? ` data-emphasis="${html(decoration.style)}"`
    : decoration.kind === 'color' ? ` data-color="${html(decoration.style)}"`
    : decoration.kind === 'bold' || decoration.kind === 'italic' ? ''
    : decoration.style === 'single' ? '' : ` data-style="${html(decoration.style)}"`;
  const opening = decoration.kind === 'highlight' ? highlightTag(html(decoration.style)) : `<${tag}${attribute}>`;
  return { text: closing ? `</${tag}>` : opening, ids, generated: true, decorationTag: { ...decoration, closing, preserveWhitespace } };
}

function decorateSegments(input: Segment[], readingWidth?: number): Segment[] {
  const result: Segment[] = [];
  for (let index = 0; index < input.length;) {
    const first = input[index++]!;
    if (!first.decorations?.length) { result.push(first); continue; }
    const group = [first], style = JSON.stringify(first.decorations);
    while (index < input.length && JSON.stringify(input[index]!.decorations) === style) group.push(input[index++]!);
    const decorations = group.some(hasInlineContent) ? first.decorations
      : group.some(part => part.text.length) ? first.decorations.filter(paintsWordWhitespace) : [];
    const ids = [...new Set(group.flatMap(part => part.ids))];
    // An underline around an empty answer area can wrap into invisible
    // lines. Keep its exact spaces and tags together if the group fits.
    let inlineMarker: Segment['inlineMarker'];
    if (readingWidth && decorations.length === 1 && decorations[0]!.kind === 'underline'
      && decorations[0]!.style === 'single' && group.every(part => !part.generated && !part.resourceLink
        && !part.externalHref && !part.inlineMarker && /^[ \u00a0\u3000]*$/u.test(part.text))) {
      const text = '<u>' + group.map(part => part.text).join('') + '</u>';
      const suffix = wordClosing.exec(input[index]?.text ?? '')?.[0] ?? '';
      if (displayWidth(text + suffix) > readingWidth) {
        result.push({ text: '[blank]', ids, generated: true, inlineMarker: { text: '[blank]' + suffix } });
        continue;
      }
      inlineMarker = { text: text + suffix };
    }
    const preserveWhitespace = group.some(part => /\s/u.test(part.text));
    const start = result.length;
    for (const d of [...decorations].reverse()) result.push(decorationBoundary(d, false, ids, preserveWhitespace));
    for (const { decorations: _, ...part } of group) result.push(part);
    for (const d of decorations) result.push(decorationBoundary(d, true, ids, preserveWhitespace));
    if (inlineMarker) for (let i = start; i < result.length; i++) result[i]!.inlineMarker = inlineMarker;
  }
  return result;
}

function appendScript(result: Segment[], group: readonly Segment[], script: 'super' | 'sub') {
  const hasContent = group.some(hasInlineContent);
  const parts = group.map(({ script: _, ...part }) => {
    if (!hasContent && part.decorations) part.decorations = part.decorations.filter(paintsWordWhitespace);
    return part;
  });
  const isBlank = (part: Segment) => !hasInlineContent(part) && !(part.text && part.decorations?.some(paintsWordWhitespace));
  let start = 0, end = parts.length;
  while (start < end && isBlank(parts[start]!)) result.push(parts[start++]!);
  if (start === end) return;
  while (end > start && isBlank(parts[end - 1]!)) end--;

  // Spaces outside the visible script keep their source run and word boundaries.
  const first = parts[start]!, last = parts[end - 1]!;
  if (!first.decorations?.some(paintsWordWhitespace)) {
    const trimmed = first.text.trimStart();
    if (trimmed !== first.text) result.push({ ...first, text: first.text.slice(0, first.text.length - trimmed.length) });
    first.text = trimmed;
  }
  let suffix: Segment | undefined;
  if (!last.decorations?.some(paintsWordWhitespace)) {
    const trimmed = last.text.trimEnd();
    if (trimmed !== last.text) suffix = { ...last, text: last.text.slice(trimmed.length) };
    last.text = trimmed;
  }
  const core = parts.slice(start, end);
  const style = JSON.stringify(first.decorations);
  const uniform = core.every(part => JSON.stringify(part.decorations) === style);
  const body = uniform ? core.map(({ decorations, ...part }) => part) : decorateSegments(core);
  const ids = [...new Set(core.flatMap(part => part.ids))];
  result.push({
    text: `${script === 'super' ? '^' : '_'}{${body.map(part => part.text).join('')}}`, ids, generated: true,
    scriptGroup: script, scriptParts: body, ...(uniform && first.decorations?.length && { decorations: first.decorations }),
  });
  if (suffix) result.push(suffix);
  for (let i = end; i < parts.length; i++) result.push(parts[i]!);
}

export function scriptSegments(input: Segment[], readingWidth?: number): Segment[] {
  const result: Segment[] = [];
  for (let index = 0; index < input.length;) {
    const part = input[index]!;
    if (!part.script) { result.push(part); index++; continue; }
    const start = index++;
    while (index < input.length && input[index]!.script === part.script) index++;
    appendScript(result, input.slice(start, index), part.script);
  }
  const decorated = decorateSegments(result, readingWidth), separated: Segment[] = [];
  let previous: Segment | undefined;
  for (const part of decorated) {
    if (part.tableBlock) { separated.push(part); previous = undefined; continue; }
    if (previous?.mathDelimiter && part.mathDelimiter) separated.push({ text: ' ', ids: [], generated: true });
    separated.push(part);
    if (part.text) previous = part;
  }
  return separated;
}
