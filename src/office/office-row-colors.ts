import { colorLabel, TEXT_COLOR_SOURCE } from '../inline-markup.js';

export function uniformRgb(colors: Iterable<string | undefined>): string | undefined {
  let result: string | undefined;
  for (const color of colors) {
    if (!color || result && color !== result) return;
    result = color;
  }
  return result;
}

// A whole shape can serve as a single color scheme, including title
// styles and white-on-dark slides. Mark occasional, explicitly colored
// rows in that context without labelling them as answers or errors.
export function rowAccents(colors: (string | undefined)[], depths?: (number | undefined)[]) {
  const groups = new Map<number, { size: number; counts: Map<string, number> }>();
  const rows = colors.map((color, i) => {
    const depth = depths?.[i] ?? 0;
    let group = groups.get(depth);
    if (!group) groups.set(depth, group = { size: 0, counts: new Map() });
    group.size++;
    if (color) group.counts.set(color, 1 + (group.counts.get(color) ?? 0));
    return group;
  });
  return colors.map((color, i) => {
    if (!color || !/^#[A-F0-9]{6}$/u.test(color) || color === '#000000' || color === '#FFFFFF') return;
    const { counts, size } = rows[i]!, count = counts.get(color)!;
    return count * 3 <= size || count === 1 && size === 2 ? color : undefined;
  });
}

const authored = new RegExp('^' + TEXT_COLOR_SOURCE + '(?= )', 'iu');

export function accentReading(text: string, colors?: readonly (string | undefined)[]) {
  if (!colors && !text.includes('[')) return text;
  return text.split('\n').map((line, i) => {
    const color = colors?.[i];
    const visible = authored.test(line) ? '\\' + line : line;
    return color ? '[' + colorLabel(color) + '] ' + visible : visible;
  }).join('\n');
}
