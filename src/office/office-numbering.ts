function roman(number: number): string | undefined {
  if (!(number > 0 && number < 4000)) return undefined;
  let out = '';
  for (const [value, token] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'],
    [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']] as const) {
    while (number >= value) {
      number -= value;
      out += token;
    }
  }
  return out;
}

const MAX_NUMBERING_LETTER_REPEATS = 4096;
const MAX_CHINESE_COUNTING_VALUE = 99999999;
const CHINESE_DIGITS = '〇一二三四五六七八九';
const CHINESE_UNITS = ['', '十', '百', '千'];
const CHINESE_GROUP_UNITS = ['', '万', '亿'];
const CIRCLED_DECIMAL_LIMIT = 20;
const CHINESE_TENS_CONVENTION = 'leading-one-spelled';
const TAIWANESE_ZERO_DIGIT = '零';
const MAX_TAIWANESE_COUNTING_THOUSAND = 999999;

function chineseGroup(group: number, zeroDigit = CHINESE_DIGITS[0]!): string {
  const digits = String(group).padStart(4, '0');
  let out = '', zero = false;
  for (let index = 0; index < 4; index++) {
    const value = digits.charCodeAt(index) - 48;
    if (!value) {
      zero = out !== '';
      continue;
    }
    if (zero) {
      out += zeroDigit;
      zero = false;
    }
    out += CHINESE_DIGITS[value]! + CHINESE_UNITS[3 - index]!;
  }
  return out;
}

function chineseCounting(number: number): string | undefined {
  if (!(number > 0 && number <= MAX_CHINESE_COUNTING_VALUE)) return undefined;
  const groups: number[] = [];
  for (let rest = number; rest; rest = Math.floor(rest / 10000)) groups.push(rest % 10000);
  let out = '', gap = false;
  for (let index = groups.length - 1; index >= 0; index--) {
    const group = groups[index]!;
    if (!group) {
      gap = true;
      continue;
    }
    if (gap && out) out += CHINESE_DIGITS[0];
    gap = false;
    out += chineseGroup(group) + CHINESE_GROUP_UNITS[index]!;
  }
  return out;
}

function taiwaneseCountingThousand(number: number): string | undefined {
  if (number < 0) return undefined;
  if (number > MAX_TAIWANESE_COUNTING_THOUSAND) return '';
  if (number === 0) return TAIWANESE_ZERO_DIGIT;
  const myriads = Math.floor(number / 10_000), remainder = number % 10_000;
  if (!myriads) {
    const glyphs = chineseGroup(remainder, TAIWANESE_ZERO_DIGIT);
    return number >= 10 && number < 20 ? glyphs.slice(1) : glyphs;
  }
  const upper = `${chineseGroup(myriads, TAIWANESE_ZERO_DIGIT)}萬`;
  if (!remainder) return upper;
  const separator = myriads % 10 === 0 || remainder < 1000 ? TAIWANESE_ZERO_DIGIT : '';
  return upper + separator + chineseGroup(remainder, TAIWANESE_ZERO_DIGIT);
}

export function formatNumber(number: number, format: string | null | undefined): string | undefined {
  if (!Number.isSafeInteger(number)) return undefined;
  if (format === 'decimal') return String(number);
  if (format === 'decimalZero') return number < 0 ? `-${String(-number).padStart(1, '0')}` : String(number).padStart(2, '0');
  if (format === 'decimalFullWidth') return String(number).replace(/[0-9]/g, digit => String.fromCharCode(digit.charCodeAt(0) + 0xfee0));
  if (format === 'chineseCounting' || format === 'chineseCountingThousand' || format === 'japaneseCounting') return chineseCounting(number);
  if (format === 'taiwaneseCountingThousand') return taiwaneseCountingThousand(number);
  if (format === 'decimalEnclosedCircle') {
    if (number > 0 && number <= CIRCLED_DECIMAL_LIMIT) return String.fromCharCode(0x2460 + number - 1);
    if (number >= 21 && number <= 35) return String.fromCharCode(0x323c + number);
    if (number >= 36 && number <= 50) return String.fromCharCode(0x328d + number);
    return undefined;
  }
  if (format === 'decimalEnclosedParen') return number > 0 && number <= 20 ? String.fromCharCode(0x2474 + number - 1) : undefined;
  if (format === 'upperRoman' || format === 'lowerRoman') {
    const value = roman(number);
    return value && format === 'lowerRoman' ? value.toLowerCase() : value;
  }
  if ((format === 'upperLetter' || format === 'lowerLetter') && number > 0) {
    const repeats = Math.floor((number - 1) / 26);
    if (repeats >= MAX_NUMBERING_LETTER_REPEATS) return undefined;
    const out = String.fromCharCode(65 + (number - 1) % 26).repeat(repeats + 1);
    return format === 'lowerLetter' ? out.toLowerCase() : out;
  }
  return undefined;
}

export function numberingFormatProvenance(format: string | null | undefined): Record<string, unknown> | undefined {
  if (format === 'chineseCounting' || format === 'chineseCountingThousand' || format === 'japaneseCounting') {
    return { profile: 'ecma-376-17.18.59-chinese-grouping', zeroDigit: CHINESE_DIGITS[0],
      tensConvention: CHINESE_TENS_CONVENTION, maxValue: MAX_CHINESE_COUNTING_VALUE };
  }
  if (format === 'taiwaneseCountingThousand') {
    return { profile: 'word-taiwanese-counting-thousand', zeroDigit: TAIWANESE_ZERO_DIGIT,
      tensConvention: 'omit-leading-one-for-10-through-19', maxValue: MAX_TAIWANESE_COUNTING_THOUSAND, pastLimit: 'empty' };
  }
  if (format === 'decimalEnclosedCircle') {
    return { profile: 'ecma-376-17.18.59-enclosed-circle', circledLimit: CIRCLED_DECIMAL_LIMIT,
      continuation: 'U+3251-U+325F for 21-35, U+32B1-U+32BF for 36-50', pastLimit: 'unresolved-above-50' };
  }
  if (format === 'decimalEnclosedParen') {
    return { profile: 'ecma-376-17.18.59-enclosed-paren', enclosedLimit: 20, pastLimit: 'unresolved-above-20' };
  }
  if (format === 'decimalFullWidth') return { profile: 'ecma-376-17.18.59-fullwidth-decimal', digits: 'U+FF10-U+FF19' };
  return undefined;
}
