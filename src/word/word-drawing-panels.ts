import type { DocDiagram, DocPrimitive } from '../doc/doc-drawing-geometry.js';
import type { DrawingCommand } from '../doc/doc-drawing-path.js';
import type { CaptionFrame } from './word-drawing-axes.js';

function title(text?: string) {
  if (!text) return;
  const match = /^(图|圖|Fig\.?|Figure)\s*(\d{1,3})$/iu.exec(text);
  if (match) return { family: match[1], n: Number(match[2]) };
  if (/^[甲乙丙丁戊己庚辛壬癸]$/u.test(text)) return { family: 'stems', n: '甲乙丙丁戊己庚辛壬癸'.indexOf(text) };
}

function translate(item: DocPrimitive, x: number) {
  const [l, t, r, b] = item.bounds;
  const path = item.path?.map((cmd): DrawingCommand => cmd[0] === 'Z' ? cmd : cmd[0] === 'C'
    ? ['C', cmd[1] - x, cmd[2], cmd[3] - x, cmd[4], cmd[5] - x, cmd[6]]
    : [cmd[0], cmd[1] - x, cmd[2]]);
  return { ...item, bounds: [l - x, t, r - x, b] as const, ...(path && { path }) };
}

function extent(item: DocPrimitive) {
  const [x, , u] = item.bounds;
  let left = Math.min(x, u), right = Math.max(x, u);
  for (const cmd of item.path ?? []) for (let i = 1; i < cmd.length; i += 2) {
    left = Math.min(left, cmd[i] as number);
    right = Math.max(right, cmd[i] as number);
  }
  return { item, left, right };
}

// A second axis or two columns of numbers alone do not establish panels.
// Require aligned, consecutive captions and a full-height empty gap between
// them. Paths, pictures and text frames must stay wholly on their own side.
export function drawingPanels(drawing: DocDiagram, frames: CaptionFrame[]) {
  const captions = frames.filter(f => f.y >= drawing.height * .75 && title(f.text) && !f.item.picture).sort((a, b) => a.x - b.x);
  if (captions.length < 2 || captions.length > 6) return;
  const first = captions[0]!, ref = title(first.text)!;
  for (const [i, f] of captions.entries()) {
    const entry = title(f.text)!;
    if (entry.family !== ref.family || entry.n !== ref.n + i || Math.abs(f.y - first.y) > drawing.height * .045) return;
  }
  const elements = drawing.items.map(extent).sort((a, b) => a.left - b.left);
  const breaks: number[] = [];
  let right = -Infinity;
  for (const el of elements) {
    if (el.left > right && Number.isFinite(right)) breaks.push((right + el.left) / 2);
    right = Math.max(el.right, right);
  }
  const limits: number[] = [0];
  for (let i = 1; i < captions.length; i++) {
    const a = captions[i - 1]!.x, b = captions[i]!.x;
    const gaps = breaks.filter(x => x > a + (b - a) * .2 && x < b - (b - a) * .2);
    if (gaps.length !== 1) return;
    limits.push(gaps[0]!);
  }
  limits.push(drawing.width);
  const panels = [];
  for (const [i, caption] of captions.entries()) {
    const left = limits[i]!, right = limits[i + 1]!;
    const members = elements.filter(e => e.left >= left && e.right <= right && e.item !== caption.item);
    if (members.length < 3 || !members.some(e => !['textbox', 'image'].includes(e.item.kind))) return;
    const items = members.map(e => translate(e.item, left));
    panels.push({ caption: caption.text!, diagram: { width: right - left, height: drawing.height, items } });
  }
  if (panels.reduce((n, p) => n + p.diagram.items.length + 1, 0) === drawing.items.length) return panels;
}
