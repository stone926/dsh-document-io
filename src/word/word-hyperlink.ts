import { stripWordSpace } from './word-text-space.js';

export interface WordHyperlink {
  target: string;
  anchor?: string;
}

export function wordHyperlinkAddress(target: unknown, anchor: unknown) {
  return (typeof target === 'string' ? target : '') + (typeof anchor === 'string' && anchor ? '#' + anchor : '');
}

// Saved HYPERLINK instructions carry a literal address, an optional bookmark
// and presentation switches. Never evaluate an operand or follow its target.
export function staticWordHyperlink(instruction: string): WordHyperlink | undefined {
  const source = stripWordSpace(instruction);
  const command = /^HYPERLINK[ \t\r\n]+/iu.exec(source);
  if (!command || /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/u.test(source)) return;
  const token = /(?:"((?:[^"\\\r\n]|\\["\\])*)"|((?:[^\s"\\]|\\["\\])+)|\\([lmnot*]))(?:[ \t\r\n]+|$)/iyu;
  token.lastIndex = command[0].length;
  let target: string | undefined, anchor: string | undefined, option: string | undefined;
  while (token.lastIndex < source.length) {
    const match = token.exec(source);
    if (!match) return;
    const flag = match[3]?.toLowerCase();
    if (flag) {
      if (option || (flag === 'l' && anchor !== undefined)) return;
      if (flag !== 'm' && flag !== 'n') option = flag;
      continue;
    }
    const value = (match[1] ?? match[2]!).replace(/\\(["\\])/gu, '$1');
    if (option === 'l') {
      if (!value) return;
      anchor = value;
    } else if (option === '*') {
      if (!/^(?:MERGEFORMAT|CHARFORMAT)$/iu.test(value)) return;
    } else if (!option) {
      if (target !== undefined) return;
      target = value;
    }
    option = undefined;
  }
  if (option || !target && !anchor || anchor && target?.includes('#')) return;
  return { target: target ?? '', ...(anchor && { anchor }) };
}
