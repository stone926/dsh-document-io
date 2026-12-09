const CJK_COMPAT = /[豈-﫿\u{2F800}-\u{2FA1F}]/gu;
const KANGXI_RADICAL = /[⼀-⿟]/u;
const CJK_WORD_CHAR = /[㐀-䶿一-鿿⼀-⿟]/u;
const NON_LATIN_HYPHEN_NEIGHBOR = /[\p{Script=Han}\p{Nd}]/u;
const LATIN_LETTER = /\p{Script=Latin}/u;

export function normalizeUnicodeCjkText(text: string): { text: string; changed: boolean } {
  let changed = false;
  let result = text;
  if (CJK_COMPAT.test(result)) {
    CJK_COMPAT.lastIndex = 0;
    result = result.replace(CJK_COMPAT, char => {
      const normalized = char.normalize('NFC');
      if (normalized !== char) changed = true;
      return normalized;
    });
  }
  if (KANGXI_RADICAL.test(result)) {
    const scalars = [...result];
    let updated = false;
    for (let i = 0; i < scalars.length; i++) {
      const char = scalars[i]!;
      if (!KANGXI_RADICAL.test(char)) continue;
      const prev = i > 0 ? scalars[i - 1]! : '';
      const next = i + 1 < scalars.length ? scalars[i + 1]! : '';
      if (!CJK_WORD_CHAR.test(prev) && !CJK_WORD_CHAR.test(next)) continue;
      const mapped = char.normalize('NFKC');
      if (mapped !== char) {
        scalars[i] = mapped;
        updated = true;
      }
    }
    if (updated) {
      result = scalars.join('');
      changed = true;
    }
  }
  return { text: result, changed };
}

export function normalizeWordSoftHyphens(text: string): string {
  if (!text.includes('­')) return text;
  const scalars = [...text];
  const output: string[] = [];
  for (let i = 0; i < scalars.length; i++) {
    const char = scalars[i]!;
    if (char !== '­') {
      output.push(char);
      continue;
    }
    const prev = i > 0 ? scalars[i - 1]! : '';
    const next = i + 1 < scalars.length ? scalars[i + 1]! : '';
    const preserveAsHyphen = (NON_LATIN_HYPHEN_NEIGHBOR.test(prev) && NON_LATIN_HYPHEN_NEIGHBOR.test(next))
      || (NON_LATIN_HYPHEN_NEIGHBOR.test(prev) && !LATIN_LETTER.test(prev) && next !== '' && NON_LATIN_HYPHEN_NEIGHBOR.test(next));
    if (preserveAsHyphen) output.push('-');
  }
  return output.join('');
}

export function normalizeNonHyphenPdfSoftHyphens(text: string): { text: string; changed: boolean } {
  if (!text.includes('­')) return { text, changed: false };
  const scalars = [...text];
  let changed = false;
  for (let i = 0; i < scalars.length; i++) {
    if (scalars[i] !== '­') continue;
    const prev = i > 0 ? scalars[i - 1]! : '';
    const next = i + 1 < scalars.length ? scalars[i + 1]! : '';
    if (NON_LATIN_HYPHEN_NEIGHBOR.test(prev) && NON_LATIN_HYPHEN_NEIGHBOR.test(next)) {
      scalars[i] = '-';
      changed = true;
    }
  }
  return changed ? { text: scalars.join(''), changed: true } : { text, changed: false };
}
