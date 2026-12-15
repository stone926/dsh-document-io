import { isPostGlyphName } from './font-glyph-names.js';

const MAC_GLYPH_NAMES = `
.notdef .null nonmarkingreturn space exclam quotedbl numbersign dollar percent ampersand quotesingle
parenleft parenright asterisk plus comma hyphen period slash zero one two three four five six seven eight
nine colon semicolon less equal greater question at A B C D E F G H I J K L M N O P Q R S T U V W X Y Z
bracketleft backslash bracketright asciicircum underscore grave a b c d e f g h i j k l m n o p q r s t u v
w x y z braceleft bar braceright asciitilde Adieresis Aring Ccedilla Eacute Ntilde Odieresis Udieresis
aacute agrave acircumflex adieresis atilde aring ccedilla eacute egrave ecircumflex edieresis iacute igrave
icircumflex idieresis ntilde oacute ograve ocircumflex odieresis otilde uacute ugrave ucircumflex udieresis
dagger degree cent sterling section bullet paragraph germandbls registered copyright trademark acute
dieresis notequal AE Oslash infinity plusminus lessequal greaterequal yen mu partialdiff summation product
pi integral ordfeminine ordmasculine Omega ae oslash questiondown exclamdown logicalnot radical florin
approxequal Delta guillemotleft guillemotright ellipsis nonbreakingspace Agrave Atilde Otilde OE oe endash
emdash quotedblleft quotedblright quoteleft quoteright divide lozenge ydieresis Ydieresis fraction currency
guilsinglleft guilsinglright fi fl daggerdbl periodcentered quotesinglbase quotedblbase perthousand
Acircumflex Ecircumflex Aacute Edieresis Egrave Iacute Icircumflex Idieresis Igrave Oacute Ocircumflex apple
Ograve Uacute Ucircumflex Ugrave dotlessi circumflex tilde macron breve dotaccent ring cedilla hungarumlaut
ogonek caron Lslash lslash Scaron scaron Zcaron zcaron brokenbar Eth eth Yacute yacute Thorn thorn minus
multiply onesuperior twosuperior threesuperior onehalf onequarter threequarters franc Gbreve gbreve
Idotaccent Scedilla scedilla Cacute cacute Ccaron ccaron dcroat
`.trim().split(/\s+/);

type GlyphNames = (glyphId: number) => { name: string; standard: boolean } | undefined;

function standardName(index: number): ReturnType<GlyphNames> {
  const name = MAC_GLYPH_NAMES[index];
  return name === undefined ? undefined : { name, standard: true };
}

export function parsePostGlyphNames(table: Buffer | undefined, glyphCount: number): GlyphNames | undefined {
  if (!table || table.length < 32) return;
  const version = table.readUInt32BE(0);
  if (version === 0x00010000 && glyphCount === MAC_GLYPH_NAMES.length) {
    return standardName;
  }
  if (table.length < 34 || table.readUInt16BE(32) !== glyphCount) return;
  if ((version === 0x00025000 || version === 0x00028000) && table.length >= 34 + glyphCount) {
    const offsets = Buffer.from(table.subarray(34, 34 + glyphCount));
    return glyphId => standardName(glyphId + offsets.readInt8(glyphId));
  }
  let offset = 34 + glyphCount * 2;
  if (version !== 0x00020000 || offset > table.length) return;
  const indices = new Uint16Array(glyphCount);
  let highestIndex = MAC_GLYPH_NAMES.length - 1;
  for (let glyphId = 0; glyphId < glyphCount; glyphId++) {
    const index = table.readUInt16BE(34 + glyphId * 2);
    indices[glyphId] = index;
    highestIndex = Math.max(highestIndex, index);
  }
  const custom: (string | undefined)[] = [];
  for (let index = MAC_GLYPH_NAMES.length; index <= highestIndex; index++) {
    if (offset >= table.length) return;
    const length = table[offset++]!;
    if (offset + length > table.length) return;
    const name = table.toString('latin1', offset, offset + length);
    custom.push(isPostGlyphName(name) ? name : undefined);
    offset += length;
  }
  return glyphId => {
    const index = indices[glyphId]!;
    if (index < MAC_GLYPH_NAMES.length) return standardName(index);
    const name = custom[index - MAC_GLYPH_NAMES.length];
    return name === undefined ? undefined : { name, standard: false };
  };
}
