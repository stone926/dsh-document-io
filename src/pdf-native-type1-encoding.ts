import { readPdfByteString } from './pdf-native-declaration-lex.js';
import { glyphNameToUnicode } from './font-pua.js';

export interface Type1Glyph { name: string; text: string; programOffset: number }
export interface Type1Encoding {
  programId: string;
  program(): { glyphs: ReadonlyMap<number, Type1Glyph>; sha256: string } | undefined;
}

const TYPE1_MATH_GLYPHS: Readonly<Record<string, string>> = {
  summationdisplay: '∑',
  summationtext: '∑',
  summation: '∑',
  productdisplay: '∏',
  producttext: '∏',
  coproductdisplay: '∐',
  coproducttext: '∐',
  integraldisplay: '∫',
  integraltext: '∫',
  contintegraldisplay: '∮',
  contintegraltext: '∮',
  uniondisplay: '⋃',
  uniontext: '⋃',
  unionmultidisplay: '⨄',
  unionmultitext: '⨄',
  unionsqdisplay: '⨆',
  unionsqtext: '⨆',
  intersectiondisplay: '⋂',
  intersectiontext: '⋂',
  logicalanddisplay: '⋀',
  logicalandtext: '⋀',
  logicalordisplay: '⋁',
  logicalortext: '⋁',
  circledotdisplay: '⨀',
  circledottext: '⨀',
  circleplusdisplay: '⨁',
  circleplustext: '⨁',
  circlemultiplydisplay: '⨂',
  circlemultiplytext: '⨂',
  parenleftbig: '(',
  parenleftBig: '(',
  parenleftbigg: '(',
  parenleftBigg: '(',
  parenrightbig: ')',
  parenrightBig: ')',
  parenrightbigg: ')',
  parenrightBigg: ')',
  parenlefttp: '⎛',
  parenleftex: '⎜',
  parenleftbt: '⎝',
  parenrighttp: '⎞',
  parenrightex: '⎟',
  parenrightbt: '⎠',
  bracketleftbig: '[',
  bracketleftBig: '[',
  bracketleftbigg: '[',
  bracketleftBigg: '[',
  bracketrightbig: ']',
  bracketrightBig: ']',
  bracketrightbigg: ']',
  bracketrightBigg: ']',
  bracketlefttp: '⎡',
  bracketleftex: '⎢',
  bracketleftbt: '⎣',
  bracketrighttp: '⎤',
  bracketrightex: '⎥',
  bracketrightbt: '⎦',
  braceleftbig: '{',
  braceleftBig: '{',
  braceleftbigg: '{',
  braceleftBigg: '{',
  bracerightbig: '}',
  bracerightBig: '}',
  bracerightbigg: '}',
  bracerightBigg: '}',
  bracelefttp: '⎧',
  braceleftmid: '⎨',
  braceleftbt: '⎩',
  bracerighttp: '⎫',
  bracerightmid: '⎬',
  bracerightbt: '⎭',
  braceex: '⎪',
  bracehtipupleft: '⏞',
  bracehtipupright: '⏞',
  bracehtipdownleft: '⏟',
  bracehtipdownright: '⏟',
  floorleftbig: '⌊',
  floorleftBig: '⌊',
  floorleftbigg: '⌊',
  floorleftBigg: '⌊',
  floorrightbig: '⌋',
  floorrightBig: '⌋',
  floorrightbigg: '⌋',
  floorrightBigg: '⌋',
  ceilingleftbig: '⌈',
  ceilingleftBig: '⌈',
  ceilingleftbigg: '⌈',
  ceilingleftBigg: '⌈',
  ceilingrightbig: '⌉',
  ceilingrightBig: '⌉',
  ceilingrightbigg: '⌉',
  ceilingrightBigg: '⌉',
  angbracketleftbig: '⟨',
  angbracketleftBig: '⟨',
  angbracketleftbigg: '⟨',
  angbracketleftBigg: '⟨',
  angbracketrightbig: '⟩',
  angbracketrightBig: '⟩',
  angbracketrightbigg: '⟩',
  angbracketrightBigg: '⟩',
  slashbig: '/',
  slashBig: '/',
  slashbigg: '/',
  slashBigg: '/',
  backslashbig: '\\',
  backslashBig: '\\',
  backslashbigg: '\\',
  backslashBigg: '\\',
  radicalbig: '√',
  radicalBig: '√',
  radicalbigg: '√',
  radicalBigg: '√',
  radicalbt: '⎷',
  radicaltp: '⌜',
  arrowtp: '↑',
  arrowbt: '↓',
  arrowdbltp: '⇑',
  arrowdblbt: '⇓',
  arrowvertex: '⏐',
  vextendsingle: '⏐',
  hatwide: 'ˆ',
  hatwider: 'ˆ',
  hatwidest: 'ˆ',
  tildewide: '˜',
  tildewider: '˜',
  tildewidest: '˜',
};

export function type1MathGlyphText(name: unknown): string | undefined {
  return typeof name === 'string' && Object.hasOwn(TYPE1_MATH_GLYPHS, name) ? TYPE1_MATH_GLYPHS[name] : undefined;
}

export function type1GlyphText(name: unknown): string | undefined {
  const math = type1MathGlyphText(name);
  if (math) return math;
  if (typeof name === 'string') return glyphNameToUnicode(name);
}

interface Token { value: string; offset: number }

function fontTokens(bytes: Uint8Array): Token[] | undefined {
  const source = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString('latin1');
  const word = /[\u0000\t\n\f\r ]+|%[^\r\n]*|[\[\]{}]|\/?[^\s\x00-\x1f\x7f-\xff()[\]{}<>/%]+/y;
  const tokens: Token[] = [];
  for (let offset = 0; offset < bytes.length;) {
    if (bytes[offset] === 40) {
      const literal = readPdfByteString(bytes, offset);
      if (!literal) return;
      tokens.push({ value: '()', offset });
      offset = literal.range.end;
      continue;
    }
    word.lastIndex = offset;
    const token = word.exec(source)?.[0];
    if (!token) return;
    if (token[0] !== '%' && !/^[\s\x00]/.test(token)) tokens.push({ value: token, offset });
    offset = word.lastIndex;
  }
  return tokens;
}

export function readType1Encoding(header: Uint8Array, fontName: string, charSet: ReadonlySet<string>): Map<number, Type1Glyph> | undefined {
  const tokens = fontTokens(header);
  if (!tokens) return;
  const closing: string[] = [];
  let dictionaryDepth = 0, named = false, isType1 = false;
  let position = 0;
  const take = (value: string) => {
    if (tokens[position]?.value !== value) return false;
    position++;
    return true;
  };
  for (; position < tokens.length; position++) {
    const token = tokens[position]!.value;
    if (token === '{' || token === '[') {
      closing.push(token === '{' ? '}' : ']');
      continue;
    }
    if (token === '}' || token === ']') {
      if (closing.pop() !== token) return;
      continue;
    }
    if (closing.length) continue;
    if (token === 'begin') dictionaryDepth++;
    if (token === 'end') {
      dictionaryDepth--;
      if (dictionaryDepth === 0) {
        named = false;
        isType1 = false;
      }
    }
    if (dictionaryDepth < 0 || token === 'eexec') return;
    if (dictionaryDepth === 1 && token === '/FontName') {
      if (named || tokens[position + 1]?.value !== '/' + fontName || tokens[position + 2]?.value !== 'def') return;
      named = true;
    }
    if (dictionaryDepth === 1 && token === '/FontType') isType1 = tokens[position + 1]?.value === '1' && tokens[position + 2]?.value === 'def';
    if (token === '/Encoding') break;
  }
  if (!named || !isType1 || closing.length || dictionaryDepth !== 1) return;
  const pattern = '/Encoding 256 array 0 1 255 { 1 index exch /.notdef put } for'.split(' ');
  if (!pattern.every(take)) return;
  const seen = new Set<number>(), glyphs = new Map<number, Type1Glyph>();
  while (take('dup')) {
    const programOffset = tokens[position - 1]!.offset;
    const literal = tokens[position++]?.value ?? '', glyph = tokens[position++]?.value;
    if (!/^\d{1,3}$/.test(literal) || !glyph?.startsWith('/') || !take('put')) return;
    const code = Number(literal), name = glyph.slice(1);
    if (code > 255 || seen.has(code)) return;
    seen.add(code);
    const text = type1GlyphText(name);
    if (text && charSet.has(name)) glyphs.set(code, { name, text, programOffset });
  }
  take('readonly');
  if (!take('def')) return;
  take('currentdict');
  if (!['end', 'currentfile', 'eexec'].every(take) || position !== tokens.length) return;
  return glyphs.size ? glyphs : undefined;
}
