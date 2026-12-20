import type { PdfiumBox, PdfiumCharacter, PdfiumImageObject, PdfiumPage } from './pdfium-engine.js';
import { maxSpatialChecks } from './pdf-native-policy.js';
import { selectedText } from './pdf-native-annotation-anchors.js';

// A label next to an icon is a locator, not an interpretation of its
// pixels. Require one isolated run, an aligned baseline and a clear side.
function neighbor(image: PdfiumImageObject, characters: PdfiumCharacter[], replacements: ReadonlyMap<number, string>) {
  const [left, top, right, bottom] = image.bbox, height = bottom - top;
  const before: PdfiumBox[] = [], after: PdfiumBox[] = [];
  for (const ch of characters) {
    const b = ch.bbox;
    if (!b || !ch.text.trim() || Math.abs((b[1] + b[3] - top - bottom) / 2) > height * 0.42) continue;
    if (b[2] <= left) before.push(b);
    else if (b[0] >= right) after.push(b);
    else return;
  }
  before.sort((a, b) => b[2] - a[2]);
  after.sort((a, b) => a[0] - b[0]);
  const close = (gap: number) => gap >= 0 && gap <= height * 0.85;
  const prior = before[0] && close(left - before[0][2]);
  const next = after[0] && close(after[0][0] - right);
  if (Boolean(prior) === Boolean(next)) return;
  const boxes = prior ? before : after;
  const area: PdfiumBox = [...boxes[0]!];
  const em = area[3] - area[1];
  if (!(em > height * 0.25 && em <= height * 1.2)) return;
  for (const box of boxes.slice(1)) {
    if ((prior ? area[0] - box[2] : box[0] - area[2]) > 0.9 * em) break;
    if (area[2] - area[0] > 32 * em || Math.abs(box[3] - area[3]) > em * 0.6) return;
    area[0] = Math.min(area[0], box[0]);
    area[1] = Math.min(area[1], box[1]);
    area[2] = Math.max(area[2], box[2]);
    area[3] = Math.max(area[3], box[3]);
  }
  const text = selectedText(area, characters, replacements, false);
  if (text && text.length <= 48 && /\p{L}/u.test(text) && !/[\p{C}\[\]]/u.test(text)) return text;
}

export function positionedImages(page: PdfiumPage, characters: PdfiumCharacter[] | undefined,
  replacements: ReadonlyMap<number, string>) {
  const images = page.imageObjects;
  if (!images?.length || !characters?.length) return images;
  let checks = 0;
  return images.map(image => {
    const [l, t, r, b] = image.bbox;
    if (b <= t || r <= l || (b - t) > page.height / 8 || (r - l) > page.width / 6 ||
      (checks += 2 * characters.length) > maxSpatialChecks) return image;
    const beside = neighbor(image, characters, replacements);
    return beside ? { ...image, beside } : image;
  });
}
