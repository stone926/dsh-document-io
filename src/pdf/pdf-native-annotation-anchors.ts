import { shortCaption } from '../office/object-caption.js';
import { displayBox } from './pdfium-engine-clip.js';
import type { PdfiumBox, PdfiumCharacter, PdfiumPage } from './pdfium-engine.js';
import { decodePdfPuaFragment } from './pdf-native-pua.js';
import { maxSpatialChecks } from './pdf-native-policy.js';
import type { PdfAnnotation, PdfStructure, PdfVisualIndex } from './pdf-structure.js';

type Placement = Pick<PdfAnnotation, 'rect' | 'quadPoints' | 'type' | 'hidden'> & { annotation: number };
export function annotationPlacements(structure?: PdfStructure) {
  const pages = new Map<number, Placement[]>();
  for (const [annotation, { rect, quadPoints, type, page, hidden }] of (structure?.annotations ?? []).entries()) {
    if (!page || type === 'Widget' || (!rect && type !== 'Redact')) continue;
    const entries = pages.get(page) ?? [];
    entries.push({ annotation, rect, quadPoints, type, hidden: structure?.incomplete || hidden });
    pages.set(page, entries);
  }
  return pages;
}

function displayed(page: PdfiumPage, points: number[]) {
  const xs: number[] = [], ys: number[] = [];
  for (let i = 0; i < points.length; i += 2) {
    xs.push(points[i]!);
    ys.push(points[i + 1]!);
  }
  const l = Math.min(...xs), b = Math.min(...ys), r = Math.max(...xs), t = Math.max(...ys);
  if (!page.cropBox || l >= r || b >= t) return;
  // Both Z order and perimeter order occur. Require four different
  // corners of an axis-aligned quad before selecting any source text.
  if (points.length === 8 && (new Set(xs).size !== 2 || new Set(ys).size !== 2
    || new Set(xs.map((x, i) => x + '/' + ys[i])).size !== 4)) return;
  const box = displayBox(l, b, r, t, page.cropBox, page.rotation);
  if (!box.every(Number.isFinite) || box[0] < -1 || box[1] < -1 || box[2] > page.width + 1 || box[3] > page.height + 1) return;
  return box;
}

function covered(box: PdfiumBox, area: PdfiumBox) {
  return box[0] >= area[0] - 1 && box[1] >= area[1] - 1 && box[2] <= area[2] + 1 && box[3] <= area[3] + 1;
}

export function selectedText(box: PdfiumBox, characters: PdfiumCharacter[], replacements: ReadonlyMap<number, string>, link: boolean) {
  const [left, top, right, bottom] = box;
  let offset = 0, text = '', gap = false, previous: PdfiumBox | undefined, first: PdfiumBox | undefined;
  for (const glyph of characters) {
    const start = offset;
    offset += glyph.text.length;
    const b = glyph.bbox;
    const space = !glyph.text.trim();
    if (!b || (b[0] + b[2]) / 2 < left || (b[0] + b[2]) / 2 > right || (b[1] + b[3]) / 2 < top || (b[1] + b[3]) / 2 > bottom) {
      if (text) {
        if (!space) gap = true;
        else if (!text.endsWith(' ')) text += ' ';
      }
      continue;
    }
    if (space) { if (text && !text.endsWith(' ')) text += ' '; continue; }
    if (gap || glyph.blankPaint || glyph.textRenderMode === 3 || glyph.textRenderMode === 7 || glyph.generated || glyph.unicodeMapError
      || glyph.rectangularClip && !covered(b, glyph.rectangularClip) || glyph.unverifiedFontId || text.length > 1024) return;
    const em = glyph.fontSize || b[3] - b[1];
    if (em <= 0 || bottom - top > 2 * em || b[3] - b[1] > 1.5 * (bottom - top)) return;
    if (previous && (b[0] < previous[0] - em / 10 || Math.abs(previous[3] - b[3]) > 0.75 * em || b[0] - previous[2] > 2 * em)) return;
    if (previous && !text.endsWith(' ') && b[0] - previous[2] > em * 0.32) text += ' ';
    text += decodePdfPuaFragment(glyph.text, start, replacements);
    previous = b;
    first ??= b;
  }
  if (!first || !previous || link && (first[0] - left > bottom - top || right - previous[2] > bottom - top)) return;
  return text.trim() || undefined;
}

// Source offsets follow the projected character stream and its font
// replacements. Loose annotation rectangles alone cannot select highlights.
export function pageVisualIndex(page: PdfiumPage, placements: Placement[] | undefined,
  characters: PdfiumCharacter[] | undefined, replacements: ReadonlyMap<number, string>): PdfVisualIndex | undefined {
  if (!placements?.length && !page.imageObjects?.length) return;
  const visual: PdfVisualIndex = { width: page.width, height: page.height };
  let checks = 0, budget = 16_384;
  const redactions = placements?.some(item => item.type === 'Redact');
  for (const { annotation, type, rect, quadPoints, hidden } of placements ?? []) {
    if (!rect) continue;
    const box = displayed(page, rect);
    if (!box) continue;
    const anchor: NonNullable<PdfVisualIndex['anchors']>[number] = { annotation, box };
    (visual.anchors ??= []).push(anchor);
    if (redactions || hidden || !characters?.length || budget < 16) continue;
    const link = type === 'Link';
    const quads = link ? [box] : quadPoints && Array.from({ length: quadPoints.length / 8 },
      (_, i) => displayed(page, quadPoints.slice(i * 8, (i + 1) * 8)));
    if (!quads?.length || (checks += characters.length * quads.length) > maxSpatialChecks) continue;
    const pieces: string[] = [];
    let last: PdfiumBox | undefined;
    for (const quad of quads) {
      if (!quad || !covered(quad, box)) break;
      const part = selectedText(quad, characters, replacements, link);
      if (!part) break;
      if (last && (quad[1] < last[1] - 1 || quad[1] < last[3] - 1 && quad[0] < last[2] - 1)) break;
      pieces.push(part);
      last = quad;
    }
    if (pieces.length !== quads.length) continue;
    const joined = pieces.join(' ').replace(/([\p{Script=Han}、，。]) (?=[\p{Script=Han}、，。])/gu, '$1');
    anchor.excerpt = shortCaption(joined, Math.min(budget, 320));
    budget -= anchor.excerpt.length;
  }
  return visual;
}
