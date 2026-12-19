import { isPuaCode, symbolMarker } from '../font/symbol-maps.js';
import { decodeOriginalPptSymbol, originalPptSymbolFont, originalPptTextBytes,
  type PptFontEvidence, type PptTextBodyEvidence } from './legacy-ppt-text.js';
import type { MasterLevels } from './ppt-binary-directory.js';
import type { PptxText } from './pptx-types.js';

export interface ParagraphReading extends Pick<PptxText, 'label' | 'text' | 'depth' | 'marker'> {
  range: ReturnType<typeof originalPptTextBytes>;
  raw?: string;
  unresolved?: number;
}

export function binaryParagraphs(body: PptTextBodyEvidence, fonts: ReadonlyMap<number, PptFontEvidence>, master?: MasterLevels) {
  const rows: ParagraphReading[] = [];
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
    const marker = code && !isPuaCode(code) && code > 32 && !(code >= 0xd800 && code <= 0xdfff)
      ? String.fromCharCode(code) : '•';
    let text = '', unresolved = 0;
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
          value += mapped ?? symbolMarker(point);
        } else value += character === '\u000b' ? '\n' : character;
      }
      if (run?.baseline && value.trim()) {
        const tag = run.baseline > 0 ? 'sup' : 'sub';
        value = '<' + tag + '>' + value + '</' + tag + '>';
      }
      text += value;
      at = stop;
    }
    rows.push({ text, label: title ? 'title' : bullet ? 'list_item' : 'paragraph',
      ...(bullet && { marker, depth: level + 1 }), ...(unresolved && { unresolved }),
      ...(original !== text && { raw: original }), range: originalPptTextBytes(body, start, end) });
  }
  return rows;
}
