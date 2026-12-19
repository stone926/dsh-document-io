import { wordGroup } from '../word/word-routes.js';
import type { DocTextPieces } from './doc-binary-pieces.js';
import type { BinaryFormatting } from './doc-binary-formatting.js';
import { DocFieldError, docCoordinates } from './doc-fields-structures.js';
import { DocumentError } from '../errors.js';
import type { WordStory } from '../word/word-types.js';

export interface StoryRange { story: WordStory; start: number; end: number }
type DocPart = keyof DocTextPieces['storyLengths'];
type Plc = { cp: number[]; records: Buffer[] };

// Story PLCs include sentinels, empty/reusable slots and CPs relative to
// the story document. The last CP may refer to the whole file.
export function storyPlc(format: BinaryFormatting, pair: number, size: number): Plc | undefined {
  let data;
  try { [data] = format.structures.pair(pair); }
  catch (error) { if (error instanceof DocFieldError) return; throw error; }
  if (data.length < 4 || (data.length - 4) % (4 + size)) return;
  const count = (data.length - 4) / (4 + size), start = 4 * (count + 1);
  if (count > 200_000) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Word story count exceeds its budget.');
  const cp = docCoordinates(data, count + 1);
  for (let i = 1; i < count; i++) if (cp[i]! < cp[i - 1]!) return;
  return { cp, records: Array.from({ length: count }, (_, i) => data.subarray(start + i * size, start + (i + 1) * size)) };
}

export class BinaryStories {
  readonly extra: StoryRange[] = [];
  // A PAGE field can have an instruction and no saved text. Its PLC slot
  // remains valid evidence even when there is no reading to publish.
  readonly slots: { part: DocPart; start: number; end: number; story?: WordStory }[] = [];
  readonly notes = new Map<number, WordStory>();
  readonly textboxes = new Map<string, WordStory | null>();
  readonly missing = new Set<DocPart>();
  readonly start = {} as Record<DocPart, number>;
  private readonly counters = new Map<string, number>();

  constructor(private readonly parsed: DocTextPieces, private readonly format: BinaryFormatting) {
    let offset = 0;
    const lengths = parsed.storyLengths;
    for (const part of ['body', 'footnotes', 'headers', 'reserved', 'annotations', 'endnotes', 'textboxes', 'headerTextboxes'] as const) {
      this.start[part] = offset;
      offset += lengths[part];
    }
    if (offset > parsed.totalChars) {
      for (const part of Object.keys(lengths) as DocPart[]) if (part !== 'body' && lengths[part]) this.missing.add(part);
      return;
    }
    this.note('footnotes', 2, 3, 2);
    this.headers();
    this.note('annotations', 4, 5, 30);
    this.note('endnotes', 46, 47, 2);
    this.boxes('textboxes', 56, 0);
    this.boxes('headerTextboxes', 58, 1);
  }

  private add(part: DocPart, kind: string, from: number, to: number, attrs: Record<string, unknown>) {
    if (from > to || to > this.parsed.storyLengths[part]) {
      this.missing.add(part);
      return;
    }
    const start = this.start[part] + from;
    let end = this.start[part] + to;
    const code = (cp: number) => this.format.structures.code(cp);
    while (end > start + 1 && code(end - 1) === 13 && code(end - 2) === 13) end--;
    if (start === end) return;
    const slot = { part, start, end, story: undefined as WordStory | undefined };
    this.slots.push(slot);
    let text = false, instruction = false;
    for (let cp = start; cp < end; cp++) {
      const n = code(cp);
      if (n === 19) {
        // An equation-only box can derive all its content from an
        // instruction, without a separator or any cached result.
        if (kind === 'textbox') { text = true; break; }
        instruction = true;
      } else if (n === 20 || n === 21) instruction = false;
      else if (!instruction && (n > 32 || n === 1 || n === 7 || n === 8)) { text = true; break; }
    }
    if (!text) return;
    const id = (this.counters.get(kind) ?? 0) + 1;
    this.counters.set(kind, id);
    const story: WordStory = { kind, id: 'binary-' + kind + '-' + id, route: wordGroup(kind) + '/' + id, rootIds: [],
      attributes: { ...attrs, origin: 'original-binary', part, cpStart: start, cpEnd: end } };
    slot.story = story;
    this.extra.push({ story, start, end });
    return story;
  }

  private note(part: 'footnotes' | 'annotations' | 'endnotes', ref: number, txt: number, size: number) {
    const length = this.parsed.storyLengths[part];
    if (!length) return;
    const refs = storyPlc(this.format, ref, size), ranges = storyPlc(this.format, txt, 0);
    if (!refs || !ranges || ranges.records.length !== refs.records.length + 1) {
      this.missing.add(part);
      return;
    }
    for (let i = 0; i < refs.records.length; i++) {
      const kind = part === 'annotations' ? 'comment' : part.slice(0, -1);
      const anchor = refs.cp[i]!, start = ranges.cp[i]!, end = ranges.cp[i + 1]!;
      if (start >= end || anchor >= this.parsed.mainChars) { this.missing.add(part); continue; }
      const story = this.add(part, kind, start, end, { noteId: i + 1, anchor });
      if (!story) continue;
      const marker = this.format.structures.code(anchor);
      if (marker === (part === 'annotations' ? 5 : 2) && !this.notes.has(anchor)) this.notes.set(anchor, story);
    }
  }

  private headers() {
    const length = this.parsed.storyLengths.headers;
    if (!length) return;
    const headings = storyPlc(this.format, 11, 0);
    if (!headings || headings.cp.at(-2) !== length - 1) { this.missing.add('headers'); return; }
    // The first six positions describe footnote and endnote separators.
    const kinds = ['header', 'header', 'footer', 'footer', 'header', 'footer'];
    const sides = ['even', 'odd', 'even', 'odd', 'first', 'first'];
    for (let i = 6; i < headings.records.length - 1; i++) {
      this.add('headers', kinds[i % 6]!, headings.cp[i]!, headings.cp[i + 1]!,
        { side: sides[i % 6], section: Math.floor(i / 6) });
    }
  }

  private boxes(part: 'textboxes' | 'headerTextboxes', pair: number, layer: number) {
    if (!this.parsed.storyLengths[part]) return;
    const ranges = storyPlc(this.format, pair, 22);
    if (!ranges) { this.missing.add(part); return; }
    for (let i = 0; i < ranges.records.length - 1; i++) {
      const box = ranges.records[i]!;
      if (box.readUInt16LE(8)) continue;
      const id = box.readUInt32LE(14);
      if (!id) continue;
      const story = this.add(part, 'textbox', ranges.cp[i]!, ranges.cp[i + 1]!,
        { shape: id, ...(layer && { outsideBody: true }) });
      if (!story) continue;
      const key = layer + ':' + id;
      this.textboxes.set(key, this.textboxes.has(key) ? null : story);
    }
  }
}
