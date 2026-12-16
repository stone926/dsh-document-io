import test from 'node:test';
import assert from 'node:assert/strict';
import { compactWordEvidence } from '../dist/word/word-export.js';
import { hash, jsonBytes } from '../dist/resource-registry.js';

const payload = Buffer.from([0xff, 0xfe, 0, 0x80]), sha256 = hash(payload);
const embedded = (extra = {}) => ({ part: 'ole.bin', encoding: 'base64', data: payload.toString('base64'), sha256, bytes: payload.length, ...extra });

test('embedded bytes that the bundle holds as a file replace their base64 copies; other bytes remain in evidence', () => {
  const valid = embedded({ unknownFact: { n: 7 } });
  const corrupt = { ...valid, data: 'YQ==' };
  const unavailable = { ...valid, sha256: 'missing' };
  const files = [
    { name: 'evidence/object/source.xml', data: Buffer.from('<object/>') },
    { name: 'evidence/object/embedded-1.bin', data: payload, encoding: 'binary' },
    { name: 'evidence/object/data.json', data: jsonBytes({ sourceEvidence: { relativePath: 'evidence/object/source.xml' }, attributes: { embeddedSources: [valid, corrupt, unavailable] } }) },
    { name: 'evidence/other/data.json', data: jsonBytes({ alternatives: [{ embeddedSources: [valid] }] }) },
  ];
  compactWordEvidence(files);
  const data = JSON.parse(files[2].data), [shared, bad, missing] = data.attributes.embeddedSources;
  assert.equal(shared.encoding, 'bundle-file'); assert.equal(shared.data, undefined);
  assert.equal(shared.relativePath, 'evidence/object/embedded-1.bin');
  assert.deepEqual(shared.unknownFact, { n: 7 });
  assert.deepEqual(bad, corrupt); assert.deepEqual(missing, unavailable);
  assert.deepEqual(data.sourceEvidence, { relativePath: 'evidence/object/source.xml' });
  assert.equal(JSON.parse(files[3].data).alternatives[0].embeddedSources[0].relativePath, 'evidence/object/embedded-1.bin');
  assert.equal(files.length, 4);
  assert.deepEqual(files[1].data, payload);
});

test('a bundle without binary files keeps its JSON files unread', t => {
  const files = [
    { name: 'meta/ir.json', data: jsonBytes({ attributes: { embeddedSources: [embedded()] }, drawingXml: '<drawing>' + '证据'.repeat(5000) + '</drawing>' }) },
    { name: 'meta/source-map.json', data: Buffer.from('{"spans":[[0,1,1,null,null,"block",false]]}\n') },
  ];
  const before = files.map(file => file.data);
  t.mock.method(JSON, 'parse', () => assert.fail('Nothing in this bundle can replace a base64 copy.'));
  compactWordEvidence(files);
  assert.deepEqual(files.map(file => file.data), before);
  assert.equal(files[0].data, before[0]);
});

test('evidence compaction copies only changed paths and shares unchanged parsed containers', t => {
  const value = { schemaVersion: 'copy-on-write-fixture',
    sourceMap: { sources: [{ sourceId: 'a', locator: { nodePath: [0, 1] } }], spans: [[0, 1, 1, null, null, 'block', false]] },
    records: [{ unchanged: { labels: ['before'] } }, { embedded: embedded(), unchanged: { labels: ['inside'] } }, { unchanged: { labels: ['after'] } }] };
  const files = [{ name: 'evidence/data.json', data: jsonBytes(value) }, { name: 'evidence/embedded.bin', data: payload, encoding: 'binary' }];
  const parse = JSON.parse, stringify = JSON.stringify;
  let parsed, rewritten;
  t.mock.method(JSON, 'parse', (...args) => {
    const value = parse(...args);
    if (value?.schemaVersion === 'copy-on-write-fixture') parsed = value;
    return value;
  });
  t.mock.method(JSON, 'stringify', (value, ...args) => {
    if (value?.schemaVersion === 'copy-on-write-fixture') rewritten = value;
    return stringify(value, ...args);
  });
  compactWordEvidence(files);
  assert.notEqual(rewritten, parsed);
  assert.equal(rewritten.sourceMap, parsed.sourceMap);
  assert.notEqual(rewritten.records, parsed.records);
  assert.equal(rewritten.records[0], parsed.records[0]);
  assert.notEqual(rewritten.records[1], parsed.records[1]);
  assert.equal(rewritten.records[1].unchanged, parsed.records[1].unchanged);
  assert.equal(rewritten.records[2], parsed.records[2]);
  assert.equal(parsed.records[1].embedded.data, payload.toString('base64'));
  assert.deepEqual(rewritten.records[1].embedded, { part: 'ole.bin', encoding: 'bundle-file', sha256, bytes: payload.length, relativePath: 'evidence/embedded.bin' });
});

for (const schemaVersion of ['word-source-map-v2', 'word-reading-v1']) test(`${schemaVersion} extension evidence shares its embedded bytes and keeps its other fields`, () => {
  const source = '<unknown>' + '扩展'.repeat(3000) + '</unknown>';
  const value = { schemaVersion, extensions: { unknown: [{ customXml: source, embedded: embedded({ unknownMetadata: { preserved: [true, null, 7] } }) }] } };
  const files = [{ name: 'meta/ir.json', data: jsonBytes(value) }, { name: 'evidence/embedded.bin', data: payload, encoding: 'binary' }];
  compactWordEvidence(files);
  const actual = JSON.parse(files[0].data), extension = actual.extensions.unknown[0];
  assert.equal(extension.customXml, source);
  assert.equal(extension.embedded.encoding, 'bundle-file');
  assert.equal(extension.embedded.relativePath, 'evidence/embedded.bin');
  assert.equal(extension.embedded.data, undefined);
  assert.deepEqual(extension.embedded.unknownMetadata, { preserved: [true, null, 7] });
  assert.equal(files.length, 2);
});
