import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { syncBuiltinESMExports } from 'node:module';
import test from 'node:test';
import zlib, { deflateSync } from 'node:zlib';
import { openCfb } from '../dist/cfb/cfb-file.js';
import { readDocPieces } from '../dist/doc/doc-binary-pieces.js';
import { docEqInstructionSha256 } from '../dist/doc/doc-eq.js';
import { readDocFields } from '../dist/doc/doc-fields.js';
import { decodeDocPicfPng, DocPictureError } from '../dist/doc/doc-picf.js';
import { applyDocFieldVisibility } from '../dist/doc/doc-styles.js';
import { docBookmarkFixture } from './doc-bookmark-fixture.js';
import { docCachedPictureFixture, docEqFieldFixture, docPicfPngFixture, docSprm } from './doc-fields-fixture.js';

function fields(fixture, config = {}, options = {}, configure = () => {}) {
  const { bytes } = fixture, ole = openCfb(bytes);
  try {
    configure(ole);
    const get = name => {
      const stream = ole.stream(name);
      return stream.read(0, stream.size);
    };
    const document = get('WordDocument'), table = get('0Table'), parsed = readDocPieces(document, table);
    const result = readDocFields(ole, document, table, parsed, config, options);
    result.issues.push(...applyDocFieldVisibility(document, table, parsed, result.entries, config));
    return result;
  } finally {
    ole.close();
  }
}

test('DOC field identity is pinned to live separator CP and its CHPX stream proof', () => {
  const fixture = docBookmarkFixture({ occurrences: 3 });
  const result = fields(fixture);
  assert.deepEqual(result.issues, []);
  assert.equal(result.entries.length, 3);
  const expectedBegins = Array.from(fixture.text.matchAll(/\x13/g), match => match.index);
  assert.deepEqual(result.entries.map(entry => entry.beginCp), expectedBegins);
  for (const entry of result.entries) {
    assert.equal(entry.storagePath, 'ObjectPool/_700');
    assert.equal(entry.mappingStatus, 'mapped');
    assert.equal(entry.currentViewAdmission, 'accepted');
    assert.equal(entry.equation.text, '\\mathrm{x}');
    assert.equal(entry.provenance.controls.separatorCp.fc, 2048 + 2 * entry.separatorCp);
    assert.equal(entry.provenance.controls.separatorCp.prls.find(property => property.opcode === '0x6A03').value, 700);
  }
  assert.deepEqual(fields(fixture, {}, { decodeEquations: false }).entries.map(entry => entry.equation), [null, null, null]);
  const incomplete = fields(fixture, { maxWordBinaryFields: 2, maxWordFieldRecords: 10 });
  assert.deepEqual(incomplete.entries.map(entry => entry.mappingStatus), ['mapped', 'mapped', 'unmapped']);
  assert.equal(incomplete.issues[0].code, 'DOC_FIELD_BUDGET_EXCEEDED');
});

test('a live field control omitted from Plcfld invalidates all field bindings', () => {
  const fixture = docBookmarkFixture({ occurrences: 2 });
  fixture.bytes.writeUInt16LE(0x13, fixture.offset(fixture.wordStream.start) + 2048 + 2);
  const result = fields(fixture);
  assert.equal(result.issues[0].code, 'DOC_FIELD_CONTROL_UNLISTED');
  assert.equal(result.issues[0].details.cp, 1);
  assert.deepEqual(result.entries.map(entry => entry.storagePath), [null, null]);
});

test('Equation Native decode failure retains the storage binding and absolute stream byte offset', () => {
  const fixture = docBookmarkFixture();
  fixture.bytes[fixture.offset(fixture.nativeStream.start) + 28] = 4;
  const result = fields(fixture);
  assert.equal(result.entries[0].mappingStatus, 'mapped');
  assert.equal(result.entries[0].storagePath, 'ObjectPool/_700');
  assert.equal(result.entries[0].equation, null);
  assert.equal(result.issues[0].code, 'DOC_FIELD_EQUATION_DECODE_FAILED');
  assert.equal(result.issues[0].details.decodeCode, 'MTEF_VERSION_UNSUPPORTED');
  assert.equal(result.issues[0].details.offset, 28);
});

test('field asset stream allocation failures abort the entire result', () => {
  const cases = [[docBookmarkFixture(), 'ObjectPool/_700/Equation Native'], [docCachedPictureFixture(), 'Data']];
  for (const [fixture, name] of cases) {
    assert.throws(() => fields(fixture, {}, {}, ole => {
      ole.stream(name).read = () => { throw Object.assign(new Error('allocation failed'), { code: 'ENOMEM' }); };
    }), { reason: 'memory-exhausted', retryable: true });
  }
});

test('QUOTE preserves the cached PICF payload, absolute offsets and visibility proof', () => {
  const spacing = docSprm(0x6412, Buffer.from([0xf0, 0, 1, 0]));
  const fixture = docCachedPictureFixture({ paragraph: spacing, compressed: true });
  const result = fields(fixture);
  assert.deepEqual(result.issues, []);
  const { instructionEvidence, picture, provenance, currentViewAdmission, visibilityEvidence } = result.entries[0];
  assert.equal(instructionEvidence.text, ' QUOTE \x01 ');
  assert.equal(provenance.cachedPictureCharacter.cp, fixture.resultCp);
  assert.deepEqual(picture.provenance.displayRole.properties.map(property => property.propertyId), [0x0104]);
  assert.equal(picture.provenance.ranges.picf.offset, fixture.location);
  assert.equal(picture.provenance.ranges.png.byteLength, fixture.payload.length);
  assert.equal(picture.sha256, createHash('sha256').update(fixture.payload).digest('hex'));
  assert.deepEqual(Buffer.from(picture.payloadBase64, 'base64'), fixture.payload);
  assert.equal(currentViewAdmission, 'accepted');
  assert.equal(visibilityEvidence.paragraph.papx.properties[0].lineSpacing.mode, 'multiple');
});

test('East Asian paragraph layout settings preserve the field visibility proof with valid operands', () => {
  const layout = [[0x2434, [0], [2]], [0x2447, [0], [2]], [0x2448, [1], [2]], [0x4439, [4, 0], [5, 0]]];
  const paragraph = Buffer.concat(layout.map(([opcode, valid]) => docSprm(opcode, Buffer.from(valid))));
  const admitted = fields(docCachedPictureFixture({ paragraph }));
  assert.deepEqual(admitted.issues, []);
  assert.equal(admitted.entries[0].currentViewAdmission, 'accepted');
  for (const [opcode, , invalid] of layout) {
    const rejected = fields(docCachedPictureFixture({ paragraph: docSprm(opcode, Buffer.from(invalid)) }));
    assert.equal(rejected.entries[0].currentViewAdmission, 'not-established');
    assert.equal(rejected.issues[0].code, 'DOC_FIELD_VISIBILITY_SPRM_INVALID');
  }
});

test('saved PNG asset evidence survives mixed field visibility and an ambiguous display role', () => {
  const hidden = fields(docCachedPictureFixture({ cachedExtra: docSprm(0x083c, Buffer.from([1])) }));
  assert.equal(hidden.entries[0].picture.status, 'ready');
  assert.equal(hidden.entries[0].mappingStatus, 'mapped');
  assert.equal(hidden.entries[0].currentViewAdmission, 'not-established');
  assert.equal(hidden.issues[0].code, 'DOC_FIELD_VISIBILITY_MIXED');

  const ambiguous = fields(docCachedPictureFixture({ picture: docPicfPngFixture({ blipProperties: [0x0104, 0x010f] }) }));
  assert.equal(ambiguous.entries[0].picture.provenance.displayRole.status, 'unverified');
  assert.equal(ambiguous.entries[0].mappingStatus, 'unmapped');
  assert.equal(ambiguous.issues[0].code, 'DOC_FIELD_PICTURE_ROLE_UNVERIFIED');
});

test('PICF PNG verifies absolute structure, checksum, scanline bounds and the full zlib extent', () => {
  const { data, payload } = docPicfPngFixture({ tag: 0x6e1 });
  const verified = decodeDocPicfPng(Buffer.concat([Buffer.alloc(23, 1), data, Buffer.alloc(3)]), 23);
  assert.deepEqual(verified.payload, payload);
  assert.equal(verified.blip.uidLength, 32);
  assert.deepEqual(verified.ranges.picf, { offset: 23, byteLength: data.length, endExclusive: 23 + data.length });
  const badChecksum = Buffer.from(data);
  badChecksum[verified.ranges.png.offset - 23 + 24] ^= 1;
  assert.throws(() => decodeDocPicfPng(badChecksum, 0), /CRC/);
  assert.throws(() => decodeDocPicfPng(docPicfPngFixture({ filters: [5] }).data, 0), /scanline filter/);
  assert.throws(() => decodeDocPicfPng(docPicfPngFixture({ raw: Buffer.alloc(1_000_000) }).data, 0), /exceed declared scanlines/);
  assert.throws(() => decodeDocPicfPng(docPicfPngFixture({ compressed: Buffer.concat([deflateSync(Buffer.alloc(21)), Buffer.of(9)]) }).data, 0),
    /trailing bytes/);
  assert.throws(() => decodeDocPicfPng(data, data.length), DocPictureError);
  assert.throws(() => decodeDocPicfPng(data, 0, { maxWordPicturePixels: 5 }), { code: 'DOCUMENT_TOO_LARGE' });
});

test('native zlib allocation failure escapes cached picture admission', t => {
  const fixture = docCachedPictureFixture();
  const mock = t.mock.method(zlib, 'inflateSync', () => { throw Object.assign(new Error('allocation failed'), { code: 'Z_MEM_ERROR' }); });
  syncBuiltinESMExports();
  try {
    assert.throws(() => fields(fixture), { reason: 'memory-exhausted', retryable: true });
  } finally {
    mock.mock.restore();
    syncBuiltinESMExports();
  }
});

test('EQ uses native font and source style positions to preserve scripts and symbol glyphs', () => {
  const instruction = ' EQ \\F(v0,() ';
  const subscriptCp = instruction.indexOf('0') + 1, symbolCp = instruction.lastIndexOf('(') + 1;
  const direct = new Map([[subscriptCp, docSprm(0x2a48, Buffer.from([2]))],
    [symbolCp, docSprm(0x6a09, Buffer.from([1, 0, 0x61, 0xf0]))]]);
  const result = fields(docEqFieldFixture({ instruction, direct }));
  assert.deepEqual(result.issues, []);
  const [entry] = result.entries;
  assert.equal(entry.currentViewAdmission, 'accepted');
  assert.equal(entry.instruction, ' EQ \\F(v0,α) ');
  assert.equal(entry.equation.text, '\\frac{v_0}{\\alpha}');
  assert.equal(entry.instructionSha256, 'a2fe3872148f716b15c3c2f9b47640037079f10a40b973db35ab99fda2c1ff8d');
  assert.equal(entry.instructionSha256, docEqInstructionSha256(entry.instruction, entry.instructionRuns));
  assert.equal(entry.instructionRuns[subscriptCp - 1].style.vertAlign, 'subscript');
  assert.equal(entry.instructionEvidence.characters.find(character => character.cp === symbolCp).symbol.font.name, 'Symbol');
});

test('nested EQ tracks original child coordinates and keeps unsafe composition partial', () => {
  const safe = fields(docEqFieldFixture({ instruction: ' EQ \\F(\x13 EQ x\x15,2) ',
    types: [49, 49], flags: [0x40, 0] }));
  assert.deepEqual(safe.issues, []);
  assert.equal(safe.entries[0].equation.text, '\\frac{x}{2}');
  assert.equal(safe.entries[1].parentBeginCp, safe.entries[0].beginCp);
  assert.equal(safe.entries[0].instructionEvidence.nestedComposition[0].placeholders[0].childBeginCp, safe.entries[1].beginCp);
  const unsafe = fields(docEqFieldFixture({ instruction: ' EQ \\F(\x13 EQ x,y\x15,2) ', types: [49, 49], flags: [0x40, 0] }));
  assert.equal(unsafe.entries[0].mappingStatus, 'mapped');
  assert.equal(unsafe.entries[0].equation.status, 'partial');
  assert.equal(unsafe.entries[0].equation.diagnostics.at(-1).code, 'DOC_EQ_NESTED_COMPOSITION_UNPROVED');
});

test('top-level table cell paragraph SPRMs preserve field visibility while nested tables stay unestablished', () => {
  const topLevel = Buffer.concat([docSprm(0x2416, Buffer.from([1])), docSprm(0x6649, Buffer.from([1, 0, 0, 0]))]);
  const admitted = fields(docCachedPictureFixture({ paragraph: topLevel }));
  assert.deepEqual(admitted.issues, []);
  assert.equal(admitted.entries[0].currentViewAdmission, 'accepted');

  const nested = Buffer.concat([docSprm(0x2416, Buffer.from([1])), docSprm(0x6649, Buffer.from([2, 0, 0, 0]))]);
  const rejected = fields(docCachedPictureFixture({ paragraph: nested }));
  assert.equal(rejected.entries[0].currentViewAdmission, 'not-established');
});

test('DOC field identity accepts language and proofing metadata while preserving the storage proof', () => {
  for (const language of [0x486D, 0x486E, 0x4873, 0x4874]) {
    for (const flag of [0, 1, 0x80, 0x81]) {
      const separatorExtra = Buffer.concat([docSprm(language, Buffer.from([4, 8])), docSprm(0x0875, Buffer.from([flag]))]);
      const result = fields(docBookmarkFixture({ separatorExtra }));
      assert.deepEqual(result.issues, []);
      const entry = result.entries[0];
      assert.equal(entry.currentViewAdmission, 'accepted');
      assert.equal(entry.storagePath, 'ObjectPool/_700');
      assert.deepEqual(entry.provenance.controls.separatorCp.prls.slice(-2).map(item => item.value), [0x0804, flag]);
    }
  }
  for (const [opcode, value, code] of [[0x0875, 2, 'DOC_FIELD_SPRM_INVALID'], [0x087f, 1, 'DOC_FIELD_SPRM_UNSUPPORTED']]) {
    const result = fields(docBookmarkFixture({ separatorExtra: docSprm(opcode, Buffer.from([value])) }));
    assert.equal(result.issues[0].code, code);
    assert.equal(result.entries[0].mappingStatus, 'unmapped');
  }
});
