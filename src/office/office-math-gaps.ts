// Only the decoders create gaps. Keep record codes, XML names and offsets
// in diagnostics. Never translate the author's own text by pattern matching it.
const labels = [
  'unreadable part', 'unreadable tail', 'unknown layout', 'unknown symbol', 'unknown operator', 'unknown accent',
  'unknown delimiter', 'unknown format', 'unknown spacing', 'unknown font', 'extra terms', 'empty formula',
  'missing term', 'missing base', 'missing numerator', 'missing denominator', 'missing subscript', 'missing superscript',
  'missing index', 'missing limit', 'missing function', 'missing row',
] as const;
export type MathGap = typeof labels[number];

const slots = new Map<string, MathGap>([
  ['num', 'missing numerator'], ['den', 'missing denominator'], ['sup', 'missing superscript'],
  ['sub', 'missing subscript'], ['deg', 'missing index'], ['lim', 'missing limit'],
  ['e', 'missing term'], ['fName', 'missing function'], ['mr', 'missing row'],
]);

export function missingMathSlot(slot: string): MathGap { return slots.get(slot) ?? 'missing term'; }

export function mathGap(kind: MathGap) { return '\\text{[' + kind + ']}'; }

export function ommlGap(message: string) {
  if (message.startsWith('missing ')) return mathGap(missingMathSlot(message.slice(8)));
  const character = /^unresolved (U\+[0-9A-F]{4,6})$/u.exec(message);
  if (character) return '\\text{[' + character[1] + ']}';
  if (message === 'source empty') return mathGap('empty formula');
  if (message.includes('fonts')) return mathGap('unknown font');
  if (message === 'unsupported delimiter') return mathGap('unknown delimiter');
  if (message === 'unsupported nary character') return mathGap('unknown operator');
  if (message === 'unsupported accent' || message === 'unsupported group character') return mathGap('unknown accent');
  if (message.startsWith('duplicate ') || message === 'ragged matrix rows') return mathGap('unknown layout');
  if (message.startsWith('uninterpreted ') || message.startsWith('unexpected ') || message === 'child inside math text') {
    return mathGap('unreadable part');
  }
  return mathGap('unknown format');
}

const body = String.raw`\[(${labels.join('|')}|U\+[0-9A-F]{4,6})\]`;
export const MATH_GAP_LABEL = new RegExp(body, 'u');
const marker = new RegExp(String.raw`\\text\{${body}\}`, 'gu');

export function formulaGaps(text: string) {
  return [...new Set(Array.from(text.matchAll(marker), m => m[1]!))];
}

export function hasFormulaContent(text: string) {
  return Boolean(text.replace(marker, '').replace(/[\s{};]/gu, ''));
}

export function withoutAccountedTail(text: string) {
  const suffix = mathGap('unreadable tail');
  return text.endsWith(suffix) ? text.slice(0, -suffix.length) : text;
}
