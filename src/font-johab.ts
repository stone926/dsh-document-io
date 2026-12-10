import iconv from 'iconv-lite';

// KS X 1001 Johab packs an initial, vowel and final into three five-bit fields.
// Empty fields also represent individual compatibility jamo.
const initials = 'ㄱㄲㄴㄷㄸㄹㅁㅂㅃㅅㅆㅇㅈㅉㅊㅋㅌㅍㅎ';
const finals = 'ㄱㄲㄳㄴㄵㄶㄷㄹㄺㄻㄼㄽㄾㄿㅀㅁㅂㅄㅅㅆㅇㅈㅊㅋㅌㅍㅎ';
const vowelCodes = [3, 4, 5, 6, 7, 10, 11, 12, 13, 14, 15, 18, 19, 20, 21, 22, 23, 26, 27, 28, 29];

function johabPair(lead: number, trail: number): string | undefined {
  if (lead >= 0x84 && lead <= 0xd3) {
    const bits = lead << 8 | trail;
    const initial = ((bits >> 10) & 31) - 2;
    const vowelCode = (bits >> 5) & 31;
    const vowel = vowelCodes.indexOf(vowelCode);
    const finalCode = bits & 31;
    if (initial < -1 || initial >= initials.length || (vowel < 0 && vowelCode !== 2)
      || finalCode < 1 || finalCode === 18 || finalCode > 29) return;
    const final = finalCode > 18 ? finalCode - 2 : finalCode - 1;
    if (initial >= 0 && vowel >= 0) return String.fromCodePoint(0xac00 + (initial * 21 + vowel) * 28 + final);
    if (initial < 0 && vowel < 0) return final ? finals[final - 1] : '\u3000';
    if (!final) return initial < 0 ? String.fromCodePoint(0x314f + vowel) : initials[initial];
    return;
  }
  // Remaining symbols and Hanja use two 94-cell KS X 1001 rows per lead.
  const firstRow = lead >= 0xd9 && lead <= 0xde ? 0xa1 + 2 * (lead - 0xd9)
    : lead >= 0xe0 && lead <= 0xf9 ? 0xca + 2 * (lead - 0xe0) : undefined;
  const offset = trail >= 0x31 && trail <= 0x7e ? trail - 0x31
    : trail >= 0x91 && trail <= 0xfe ? 78 + trail - 0x91 : undefined;
  if (firstRow === undefined || offset === undefined) return;
  const row = firstRow + Math.floor(offset / 94);
  const column = 0xa1 + offset % 94;
  if (row === 0xa4 && column < 0xd4) return;
  const value = iconv.decode(Buffer.from([row, column]), 'cp949');
  return value.length === 1 && value !== '\ufffd' ? value : undefined;
}

export function decodeJohab(bytes: Buffer): string {
  const text: string[] = [];
  for (let at = 0; at < bytes.length; at++) {
    const lead = bytes[at]!;
    if (lead < 0x80) text.push(String.fromCharCode(lead));
    else {
      const pair = at + 1 < bytes.length ? johabPair(lead, bytes[at + 1]!) : undefined;
      text.push(pair ?? '\ufffd');
      if (pair !== undefined) at++;
    }
  }
  return text.join('');
}
