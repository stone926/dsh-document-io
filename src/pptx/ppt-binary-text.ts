import { scriptText } from '../office/office-scripts.js';
import { rowAccents, uniformRgb } from '../office/office-row-colors.js';
import { GDI_CHARSET_SYMBOL } from '../font/font-charset.js';
import { canonicalSymbolFont, decodeSymbol, isPuaCode, UNKNOWN_SYMBOL } from '../font/symbol-maps.js';
import { decodeOriginalPptSymbol, originalPptSymbolFont, originalPptTextBytes,
  type PptFontEvidence, type PptTextBodyEvidence } from './legacy-ppt-text.js';
import type { PptNumberRecord, shapeNumbering } from './ppt-binary-numbering.js';
import type { MasterLevels } from './ppt-binary-directory.js';
import type { PptxText } from './pptx-types.js';

export interface ParagraphReading extends Pick<PptxText, 'label' | 'text' | 'depth' | 'marker'> {
  accentColors?: string[];
  range: ReturnType<typeof originalPptTextBytes>;
  raw?: string;
  unresolved?: number;
  numbering?: PptNumberRecord;
}

function bulletMark(code: number | undefined, font: PptFontEvidence | undefined) {
  if (!code || code <= 32 || code >= 0xd800 && code <= 0xdfff) return '•';
  if (font && (code <= 0xff || isPuaCode(code)) && (font.charset === GDI_CHARSET_SYMBOL || canonicalSymbolFont(font.name))) {
    return !font.embeddedFaces && decodeSymbol(font.name, code.toString(16))[0]?.trim() || '•';
  }
  return isPuaCode(code) ? '•' : String.fromCharCode(code);
}

export function binaryParagraphs(body: PptTextBodyEvidence, fonts: ReadonlyMap<number, PptFontEvidence>,
  master?: MasterLevels, numbering?: ReturnType<typeof shapeNumbering>) {
  const rows: ParagraphReading[] = [];
  const colors: (string | undefined)[] = [];
  const levels = master?.get(body.textType);
  const paragraphs = body.paragraphs ?? [], runs = body.runs ?? [];
  let pf = 0, cf = 0, offset = 0;
  for (const original of body.text.split('\r')) {
    const start = offset, end = offset + original.length;
    offset = end + 1;
    if (!original.trim() || body.slideNumber && original.trim() === '*') continue;
    while (pf < paragraphs.length && paragraphs[pf]!.end <= start) pf++;
    const style = paragraphs[pf];
    const level = style?.level ?? 0, base = levels?.get(level), root = levels?.get(0);
    const title = body.textType === 0 || body.textType === 6;
    const bullet = !title && (style?.bullet ?? base?.bullet ?? root?.bullet);
    const code = style?.character ?? base?.character ?? root?.character;
    while (cf < runs.length && runs[cf]!.end <= start) cf++;
    const number = numbering?.(runs[cf], level, !!bullet);
    const fontIndex = style?.bulletFont ?? base?.bulletFont ?? root?.bulletFont;
    const marker = number?.label ?? (bullet ? bulletMark(code, fontIndex === undefined ? undefined : fonts.get(fontIndex)) : undefined);
    let text = '', unresolved = 0;
    const rgb: (string | undefined)[] = [];
    for (let at = start; at < end;) {
      while (cf < runs.length && runs[cf]!.end <= at) cf++;
      const run = runs[cf], stop = run ? Math.min(run.end, end) : end;
      const source = body.text.slice(at, stop);
      const font = run && originalPptSymbolFont(run, fonts);
      let value = '';
      for (const character of source) {
        const point = character.codePointAt(0)!;
        if (isPuaCode(point)) {
          const mapped = font && run && decodeOriginalPptSymbol(font, run, point.toString(16))[0];
          if (!mapped) unresolved++;
          value += mapped ?? UNKNOWN_SYMBOL;
        } else value += character === '\u000b' ? '\n' : character;
      }
      if (value.trim()) rgb.push(run?.rgb);
      if (run?.baseline && value.trim()) {
        value = scriptText(value, run.baseline > 0 ? 'sup' : 'sub');
      } else value = scriptText(value);
      text += value;
      at = stop;
    }
    colors.push(!title && !text.includes('\n') ? uniformRgb(rgb) : undefined);
    rows.push({ text, label: title ? 'title' : bullet ? 'list_item' : 'paragraph',
      ...(bullet && { marker, depth: level + 1 }), ...(number && { numbering: number.record }), ...(unresolved && { unresolved }),
      ...(original !== text && { raw: original }), range: originalPptTextBytes(body, start, end) });
  }
  rowAccents(colors, rows.map(row => row.depth)).forEach((color, i) => { if (color) rows[i]!.accentColors = [color]; });
  return rows;
}
