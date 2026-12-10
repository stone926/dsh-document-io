import { packageParts, relationships, relationshipsPart, R, W } from './word-docx-fixture.js';

export const FONT_TABLE_PART = 'words/fonts.xml';
export const REGULAR_PART = 'words/assets/regular.odttf';
export const BOLD_PART = 'words/assets/bold.ttf';
const NUMBERING_PART = 'words/lists.xml';
const STYLES_PART = 'words/styles.xml';
const KEY = '{00112233-4455-6677-8899-AABBCCDDEEFF}';
const REVERSED_KEY = Buffer.from('ffeeddccbbaa99887766554433221100', 'hex');

export function fontWithCmap(entries, glyphNames = []) {
  const maxp = Buffer.alloc(32);
  maxp.writeUInt32BE(0x00010000);
  maxp.writeUInt16BE(Math.max(...entries.map(([, glyph]) => glyph)) + 1, 4);
  const cmap = Buffer.alloc(28 + 12 * entries.length);
  cmap.writeUInt16BE(1, 2);
  cmap.writeUInt16BE(3, 4);
  cmap.writeUInt16BE(10, 6);
  cmap.writeUInt32BE(12, 8);
  cmap.writeUInt16BE(12, 12);
  cmap.writeUInt32BE(cmap.length - 12, 16);
  cmap.writeUInt32BE(entries.length, 24);
  [...entries].sort(([left], [right]) => left - right).forEach(([code, glyph], index) => {
    const at = 28 + index * 12;
    cmap.writeUInt32BE(code, at);
    cmap.writeUInt32BE(code, at + 4);
    cmap.writeUInt32BE(glyph, at + 8);
  });
  const tables = [['cmap', cmap], ['maxp', maxp]];
  if (glyphNames.length) {
    const post = Buffer.alloc(34 + 2 * glyphNames.length);
    post.writeUInt32BE(0x00020000);
    post.writeUInt16BE(glyphNames.length, 32);
    const names = [];
    for (const [index, name] of glyphNames.entries()) {
      if (name === '.notdef') continue;
      post.writeUInt16BE(258 + names.length, 34 + 2 * index);
      names.push(Buffer.concat([Buffer.of(name.length), Buffer.from(name)]));
    }
    tables.push(['post', Buffer.concat([post, ...names])]);
  }
  const directory = Buffer.alloc(12 + 16 * tables.length);
  directory.writeUInt32BE(0x00010000);
  directory.writeUInt16BE(tables.length, 4);
  directory.writeUInt16BE(32, 6);
  directory.writeUInt16BE(1, 8);
  directory.writeUInt16BE(16 * tables.length - 32, 10);
  let offset = directory.length;
  for (const [index, [name, table]] of tables.entries()) {
    const at = 12 + 16 * index;
    directory.write(name, at);
    directory.writeUInt32BE(offset, at + 8);
    directory.writeUInt32BE(table.length, at + 12);
    offset += table.length;
  }
  return Buffer.concat([directory, ...tables.map(([, table]) => table)]);
}

const regularCmap = [[0x03b1, 1], [0x03b2, 2], [0x03b3, 3], [0x25c6, 3], [0xe100, 1], [0xe102, 3], [0xf034, 2]];
const boldCmap = [[0x03b2, 1], [0xe100, 1]];

function obfuscate(bytes) {
  const encoded = Buffer.from(bytes);
  for (let at = 0; at < 32; at++) encoded[at] ^= REVERSED_KEY[at % 16];
  return encoded;
}

export function embeddedWordParts({ regular = fontWithCmap(regularCmap), bold = fontWithCmap(boldCmap), duplicate = false,
  duplicateTable = false, fontName = 'Proof Font', styles } = {}) {
  const wordFont = `<w:font w:name="${fontName}"><w:embedRegular r:id="reg" w:fontKey="${KEY}"/><w:embedBold r:id="bold" w:fontKey="{00000000-0000-0000-0000-000000000000}"/>
    ${duplicate ? `<w:embedRegular r:id="alt" w:fontKey="${KEY}"/>` : ''}</w:font>`;
  const fonts = `<w:fonts xmlns:w="${W}" xmlns:r="${R.slice(0, -1)}">${wordFont}</w:fonts>`;
  const useFont = `<x:rFonts x:ascii="${fontName}" x:hAnsi="${fontName}" x:cs="${fontName}"/>`;
  const run = (text, properties = '') => `<x:r><x:rPr>${useFont}${properties}</x:rPr><x:t>${text}</x:t></x:r>`;
  const paragraph = (label, contents) => `<x:p><x:r><x:t xml:space="preserve">${label} </x:t></x:r>${contents}</x:p>`;
  const body = paragraph('Regular', run('\ue100')) + paragraph('Bold', run('\ue100', '<x:b/>'))
    + paragraph('Complex', run('\ue100', '<x:cs/><x:bCs/>'))
    + paragraph('Missing italic face', run('\ue100', '<x:i/>'))
    + paragraph('Different font slot', `<x:r><x:rPr><x:rFonts x:ascii="${fontName}" x:hAnsi="Unrelated"/></x:rPr><x:t>\ue100</x:t></x:r>`)
    + paragraph('Explicit', `<x:r><x:rPr><x:rFonts x:hAnsi="Unrelated"/></x:rPr><x:sym x:font="${fontName}" x:char="F034"/></x:r>`)
    + paragraph('Math', `<m:oMath><m:r><w:rPr>${useFont}</w:rPr><m:t>\ue100</m:t></m:r></m:oMath>`)
    + '<x:p><x:pPr><x:numPr><x:ilvl x:val="0"/><x:numId x:val="1"/></x:numPr></x:pPr><x:r><x:t>Bullet</x:t></x:r></x:p>'
    + paragraph('Ambiguous glyph', run('\ue102'));
  const numbering = `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>
    <w:numFmt w:val="bullet"/><w:lvlText w:val="\ue100"/><w:rPr><w:rFonts w:hAnsi="${fontName}"/></w:rPr></w:lvl></w:abstractNum>
    <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
  const rels = [['table', `${R}fontTable`, 'fonts.xml'], ['lists', `${R}numbering`, 'lists.xml']];
  if (duplicateTable) rels.push(['anotherTable', `${R}fontTable`, 'fonts.xml']);
  if (styles) rels.push(['styles', `${R}styles`, 'styles.xml']);
  return packageParts(body, { main: 'words/doc.xml', rels,
    contentTypes: {
      [FONT_TABLE_PART]: 'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml',
      [NUMBERING_PART]: 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml',
      ...(styles && { [STYLES_PART]: 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml' }),
      [REGULAR_PART]: 'application/vnd.openxmlformats-officedocument.obfuscatedFont',
      [BOLD_PART]: 'application/x-font-ttf',
    }, extra: { [FONT_TABLE_PART]: fonts, [NUMBERING_PART]: numbering, [REGULAR_PART]: obfuscate(regular), [BOLD_PART]: bold,
      ...(styles && { [STYLES_PART]: `<w:styles xmlns:w="${W}">${styles}</w:styles>` }),
      [relationshipsPart(FONT_TABLE_PART)]: relationships([['reg', `${R}font`, 'assets/regular.odttf'], ['bold', `${R}font`, 'assets/bold.ttf'],
        ['alt', `${R}font`, 'https://example.invalid/font', true]]),
    } });
}

export function rankedSymbolWordParts(repeat = 1) {
  const parts = embeddedWordParts({ fontName: 'Wingdings' });
  const source = '\uf034'.repeat(repeat);
  parts['words/doc.xml'] = parts['words/doc.xml'].replace('<x:t>\ue100</x:t>', `<x:t>${source}</x:t>`)
    .replace('<m:t>\ue100</m:t>', `<m:t>${source}</m:t>`);
  parts[NUMBERING_PART] = parts[NUMBERING_PART].replace('w:val="\ue100"', `w:val="${source}"`);
  return parts;
}
