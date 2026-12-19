import { formatNumber } from '../office/office-numbering.js';
import { decodeSymbol, isPuaCode } from '../font/symbol-maps.js';
import type { WordObject } from '../word/word-types.js';
import { binaryProperties } from './doc-binary-properties.js';
import type { BinaryFormatting, ParagraphFormat } from './doc-binary-formatting.js';
import { readBinaryFonts } from './doc-binary-symbols.js';
import { DocFieldError, type DocFieldStructures, visibilityError } from './doc-fields-structures.js';

const formats = new Map([
  [0, 'decimal'], [1, 'upperRoman'], [2, 'lowerRoman'], [3, 'upperLetter'], [4, 'lowerLetter'],
  [11, 'japaneseCounting'], [14, 'decimalFullWidth'], [18, 'decimalEnclosedCircle'], [22, 'decimalZero'],
  [23, 'bullet'], [27, 'decimalEnclosedParen'], [35, 'taiwaneseCountingThousand'],
  [37, 'chineseCounting'], [39, 'chineseCountingThousand'], [255, 'none'],
]);

interface Level { start: number; format?: string; template: string; restart: number; legal: boolean; offset: number; font?: string }
interface List { id: number; levels: Level[] }

function invalid(): never { throw visibilityError('LIST_INVALID', 'Invalid Word list definition.'); }

function lists(structures: DocFieldStructures, table: Buffer): List[] {
  const [plf, loc] = structures.pair(73), [lfo, override] = structures.pair(74);
  if (plf.length < 2 || lfo.length < 4) invalid();
  const count = plf.readUInt16LE(), overrides = lfo.readUInt32LE();
  if (count > 2046 || overrides > 2046 || plf.length < 2 + 28 * count || lfo.length < 4 + 16 * overrides) invalid();
  const definitions = new Map<number, Level[]>();
  const fonts = readBinaryFonts(structures);
  // lcbPlfLst describes the fixed headers. The variable LVLs immediately
  // follow these headers and have their own bounded operand and text sizes.
  let at = loc.offset + 2 + 28 * count;
  let end = override.offset >= at ? override.offset : table.length;
  const level = (i: number): Level => {
    const offset = at;
    if (at + 28 > end) invalid();
    const start = table.readInt32LE(at), format = formats.get(table[at + 4]!);
    const flags = table[at + 5]!, restart = flags & 8 ? table[at + 26]! : i;
    const bytes = table[at + 24]!, chpx = at + 28 + table[at + 25]!;
    at = chpx + bytes;
    if (at + 2 > end) invalid();
    const n = table.readUInt16LE(at);
    at += 2;
    if (n > 1024 || at + 2 * n > end) invalid();
    const template = table.toString('utf16le', at, at + 2 * n);
    let font: string | undefined;
    if (format === 'bullet' && bytes) {
      const properties = binaryProperties(table.subarray(chpx, chpx + bytes), chpx, () => {});
      const ref = properties.find(p => Number(p.opcode) === 0x4a4f);
      if (ref) font = fonts?.[ref.value]?.name;
    }
    at += 2 * n;
    return { start, format, template, legal: !!(flags & 4), restart, offset, font };
  };
  for (let n = 0; n < count; n++) {
    const pos = 2 + n * 28, id = plf.readInt32LE(pos);
    if (definitions.has(id)) invalid();
    definitions.set(id, Array.from({ length: plf[pos + 26]! & 1 ? 1 : 9 }, (_, i) => level(i)));
  }
  at = override.offset + 4 + 16 * overrides;
  end = override.offset + lfo.length;
  const result: List[] = [];
  for (let n = 0; n < overrides; n++) {
    const pos = 4 + n * 16, id = lfo.readInt32LE(pos), size = lfo[pos + 12]!;
    const levels = definitions.get(id)?.slice() ?? [];
    if (size > 9 || at + 4 > end) invalid();
    at += 4; // LFOData.cp
    for (let k = 0; k < size; k++) {
      if (at + 8 > end) invalid();
      const flags = table[at + 4]!, i = flags & 15;
      if (i >= 9) invalid();
      const start = table.readInt32LE(at);
      at += 8;
      const original = levels[i], replacement = flags & 32 ? level(i) : undefined;
      if (original) levels[i] = { ...(replacement ?? original),
        start: flags & 16 ? replacement?.start ?? start : original.start };
    }
    result.push({ id, levels });
  }
  return result;
}

export class BinaryLists {
  private definitions?: List[];
  private readonly counters = new Map<string, Map<number, number>>();

  constructor(private readonly formatting: BinaryFormatting, private readonly table: Buffer) {}

  attach(object: WordObject, paragraph: ParagraphFormat) {
    const raw = paragraph.ilfo, level = paragraph.ilvl ?? 0;
    if (!raw || raw === 0xf801) return;
    if (!this.definitions) {
      try { this.definitions = lists(this.formatting.structures, this.table); }
      catch (error) {
        if (!(error instanceof DocFieldError)) throw error;
        this.definitions = [];
      }
    }
    const numId = raw >= 0xf802 ? 0x10000 - raw : raw;
    const list = this.definitions[numId - 1];
    const definition = list?.levels[level];
    const numbering = { numId, ilvl: level, status: 'unresolved', numFmt: definition?.format };
    object.attributes.numbering = numbering;
    if (!list || !definition?.format) return;
    const key = object.storyId + ':' + numId;
    const counters = this.counters.get(key) ?? new Map<number, number>();
    this.counters.set(key, counters);
    for (const k of counters.keys()) if (k > level && level < list.levels[k]!.restart) counters.delete(k);
    if (definition.start < 0 || definition.start > 32767) return;
    counters.set(level, (counters.get(level) ?? definition.start - 1) + 1);
    let marker = '';
    for (const ch of definition.template) {
      const index = ch.codePointAt(0)!;
      if (definition.format === 'bullet') {
        marker += isPuaCode(index) ? decodeSymbol(definition.font, index.toString(16))[0] ?? '•' : ch;
      } else if (index <= 8) {
        const ref = list.levels[index];
        if (!ref || index > level) return;
        const value = formatNumber(counters.get(index) ?? ref.start, definition.legal ? 'decimal' : ref.format);
        if (value === undefined) return;
        marker += value;
      } else marker += ch;
    }
    if (/[\u0000-\u001f]/u.test(marker)) return;
    object.attributes.resolvedMarker = marker;
    Object.assign(numbering, { status: 'resolved', resolvedMarker: marker, numberingState: Object.fromEntries(counters),
      listId: list.id, levelOffset: definition.offset, lvlText: definition.template });
  }
}
