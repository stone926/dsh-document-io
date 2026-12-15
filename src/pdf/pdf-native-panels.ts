import type { PdfiumBox, PdfiumCharacter, PdfiumPage } from './pdfium-engine.js';
import { isPdfWhitespace, pdfWhitespaceOnly, type PdfOffsetRange } from './pdf-native-source.js';

const alignmentTolerance = 1;
const maxPanelChecks = 2_000_000;

export interface PdfPanelLine {
  sourceLine: number;
  sourceLineOffsetUtf16: number;
  sourceRangeUtf16: PdfOffsetRange;
  bbox: PdfiumBox;
  panel?: number;
}

export interface PdfPanelReading {
  frames: PdfiumBox[];
  lines: PdfPanelLine[];
  sourceLines: string[];
}

function aligned(first: number, second: number) {
  return Math.abs(first - second) <= alignmentTolerance;
}

function axes(positions: number[]) {
  const distinct: number[] = [];
  for (const position of positions.sort((left, right) => left - right)) {
    if (!distinct.length || !aligned(distinct.at(-1)!, position)) distinct.push(position);
  }
  return distinct;
}

function panelFrames(page: PdfiumPage) {
  const frames = page.strokedFrames;
  if (!frames || frames.length < 3) return;
  const candidates: PdfiumBox[][] = [];
  for (const frame of frames) {
    const width = frame[2] - frame[0], height = frame[3] - frame[1];
    const group = candidates.find(([first]) => aligned(first![2] - first![0], width)
      && aligned(first![3] - first![1], height));
    if (!group) candidates.push([frame]);
    else if (!group.some(existing => existing.every((coordinate, i) => aligned(coordinate, frame[i]!)))) group.push(frame);
  }
  const grids: PdfiumBox[][] = [];
  for (const group of candidates) {
    if (group.length < 3) continue;
    const [left, top, right, bottom] = group[0]!;
    const width = right - left, height = bottom - top;
    const columns = axes(group.map(box => box[0])), rows = axes(group.map(box => box[1]));
    const capacity = columns.length * rows.length;
    if (columns.length < 2 || rows.length < 2 || capacity < group.length || capacity - group.length >= columns.length
      || capacity * width * height < 0.30 * page.width * page.height
      || columns.some((x, i) => i > 0 && x - columns[i - 1]! < 1.08 * width + alignmentTolerance)
      || rows.some((y, i) => i > 0 && y - rows[i - 1]! < 1.08 * height + alignmentTolerance)) continue;
    const slots = rows.flatMap(y => columns.map(x => group.filter(frame => aligned(frame[0], x) && aligned(frame[1], y))));
    if (slots.some(slot => slot.length > 1)) continue;
    const grid = slots.map(slot => slot[0]);
    const placed = grid.slice(0, group.length);
    if (placed.every((frame): frame is PdfiumBox => frame !== undefined) && grid.slice(group.length).every(frame => frame === undefined)) {
      grids.push(placed);
    }
  }
  if (grids.length === 1) return grids[0];
}

function contains([left, top, right, bottom]: PdfiumBox, box: PdfiumBox) {
  return box[0] >= left && box[1] >= top && box[2] <= right && box[3] <= bottom;
}

function enclosing(first: PdfiumBox, second: PdfiumBox): PdfiumBox {
  return [Math.min(first[0], second[0]), Math.min(first[1], second[1]), Math.max(first[2], second[2]), Math.max(first[3], second[3])];
}

function positioned(character: PdfiumCharacter) {
  const box = character.bbox;
  if (box?.every(Number.isFinite) && box[0] <= box[2] && box[1] <= box[3]
    && Number.isFinite(character.horizontalBaseline) && character.fontSize > 0) return box;
}

function verticalBreak(previous: PdfiumCharacter, current: PdfiumCharacter) {
  const first = previous.bbox!, second = current.bbox!;
  const leading = Math.max(previous.fontSize, current.fontSize) * 0.72;
  return (second[1] > first[3] || first[1] > second[3])
    && Math.abs(previous.horizontalBaseline! - current.horizontalBaseline!) > leading;
}

function orderPanelLines(frames: PdfiumBox[], characters: PdfiumCharacter[], blankDeclarations: ReadonlySet<number>) {
  const firstTop = frames[0]![1], lastBottom = Math.max(...frames.map(frame => frame[3]));
  const margins = { before: [] as PdfPanelLine[], after: [] as PdfPanelLine[] };
  const panels = frames.map(() => [] as PdfPanelLine[]);
  const destinations = [...panels, margins.before, margins.after];
  let sourceLine = 1, sourceLineOffsetUtf16 = 0, offset = 0, segmentStart = 0, segmentEnd = 0, previousCr = false, authoredSpace = false;
  let previous: PdfiumCharacter | undefined;
  let fragment: PdfPanelLine | undefined, destination: PdfPanelLine[] | undefined;
  let declaredSpace: PdfiumBox | undefined | null;
  const destinationIndex = (box: PdfiumBox) => {
    const panel = frames.findIndex(frame => contains(frame, box));
    return panel >= 0 ? panel : box[3] <= firstTop ? frames.length : box[1] >= lastBottom ? frames.length + 1 : -1;
  };
  const makeFragment = (box: PdfiumBox, index: number, start: number, end: number): PdfPanelLine => ({
    sourceLine, sourceLineOffsetUtf16, sourceRangeUtf16: [start, end], bbox: box, ...(index < frames.length && { panel: index + 1 }),
  });
  const flush = (end: number) => {
    if (fragment) {
      fragment.sourceRangeUtf16[1] = end;
      destination!.push(fragment);
      fragment = undefined;
    } else if (declaredSpace) {
      const index = destinationIndex(declaredSpace);
      if (index >= 0) destinations[index]!.push(makeFragment(declaredSpace, index, 0, end));
    }
    declaredSpace = undefined;
  };
  for (const character of characters) {
    if (character.text === '\r' || character.text === '\n') {
      flush(offset);
      if (character.text === '\r' || !previousCr) sourceLine++;
      sourceLineOffsetUtf16 += offset + 1;
      offset = segmentStart = segmentEnd = 0;
      previousCr = character.text === '\r';
      authoredSpace = false;
      previous = undefined;
      continue;
    }
    previousCr = false;
    if (/[\r\n]/u.test(character.text)) return;
    const end = offset + character.text.length;
    if (Array.from(character.text).every(isPdfWhitespace)) {
      authoredSpace ||= !character.generated;
      if (!character.generated && declaredSpace !== null && blankDeclarations.has(sourceLine)) {
        const box = positioned(character);
        declaredSpace = box ? declaredSpace ? enclosing(declaredSpace, box) : box : null;
      }
      offset = end;
      continue;
    }
    const box = positioned(character);
    if (character.generated || !box) return;
    const index = destinationIndex(box);
    if (index < 0) return;
    const next = destinations[index]!;
    if (fragment && (destination !== next || verticalBreak(previous!, character))) {
      flush(authoredSpace ? offset : segmentEnd);
      segmentStart = offset;
    }
    if (fragment) {
      fragment.bbox = enclosing(fragment.bbox, box);
    } else {
      fragment = makeFragment(box, index, segmentStart, end);
      destination = next;
    }
    segmentEnd = end;
    authoredSpace = false;
    previous = character;
    offset = end;
  }
  flush(offset);
  if (panels.some(rows => rows.filter(row => !blankDeclarations.has(row.sourceLine)).length < 2)) return;
  return { panels, margins };
}

function repeatedFooters(panels: PdfPanelLine[][], frames: PdfiumBox[], lines: string[]) {
  type Footer = { x: number; y: number; line: PdfPanelLine };
  const footers = new Map<string, Map<number, Footer | undefined>>();
  for (const [index, rows] of panels.entries()) {
    const frame = frames[index]!;
    for (const line of rows) {
      const [x, y] = line.bbox;
      if (y < frame[3] - (frame[3] - frame[1]) * 0.12) continue;
      const key = lines[line.sourceLine - 1]!.slice(...line.sourceRangeUtf16).trim().replace(/\s+\p{Nd}+$/u, '');
      if (key.length < 4) continue;
      const candidate = { x: x - frame[0], y: y - frame[1], line };
      const matches = footers.get(key);
      if (matches) matches.set(index, matches.has(index) ? undefined : candidate);
      else footers.set(key, new Map([[index, candidate]]));
    }
  }
  const confirmed = new Set<PdfPanelLine>();
  for (const candidates of footers.values()) {
    const matches = [...candidates.values()].filter((entry): entry is Footer => entry !== undefined);
    for (const entry of matches) {
      if (matches.some(other => other.line.panel !== entry.line.panel && aligned(entry.x, other.x) && aligned(entry.y, other.y))) {
        confirmed.add(entry.line);
      }
    }
  }
  return confirmed;
}

export function pdfPanelReading(page: PdfiumPage, lines: string[], characters: PdfiumCharacter[],
  declarations?: ReadonlyMap<number, PdfOffsetRange>): PdfPanelReading | undefined {
  const frames = panelFrames(page);
  if (!frames || characters.length * frames.length > maxPanelChecks) return;
  const blankDeclarations = new Set(Array.from(declarations?.keys() ?? []).filter(line => pdfWhitespaceOnly(lines[line - 1]!)));
  const groups = orderPanelLines(frames, characters, blankDeclarations);
  if (!groups) return;
  const { panels, margins } = groups;
  const footers = repeatedFooters(panels, frames, lines);
  return { frames, sourceLines: lines, lines: margins.before.concat(
    panels.flatMap(rows => rows.filter(line => !footers.has(line)).concat(rows.filter(line => footers.has(line)))), margins.after) };
}
