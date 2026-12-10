const NON_LATIN_HYPHEN_NEIGHBOR = /[\p{Script=Han}\p{Nd}]/u;
const LATIN_LETTER = /\p{Script=Latin}/u;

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
