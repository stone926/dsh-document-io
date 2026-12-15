import assert from 'node:assert/strict';
import test from 'node:test';
import { createHash } from 'node:crypto';
import sharp from 'sharp';
import { restoreOriginalFields } from '../dist/word/word-original-fields.js';
import { WordPackage } from '../dist/word/word-package.js';
import { R, buildGraph, buildLimits, docx, objectsOf, sourceXmlOf } from './word-docx-fixture.js';

const pixels = await sharp({ create: { width: 2, height: 3, channels: 3, background: '#1864d2' } }).png().toBuffer();
const digest = createHash('sha256').update(pixels).digest('hex'), name = 'dshPic_' + 'e'.repeat(24);
const drawing = '<w:r><w:pict><v:shape><v:imagedata r:id="img"/></v:shape></w:pict></w:r>';
const control = (kind, properties) => `<w:r>${properties ? `<w:rPr>${properties}</w:rPr>` : ''}<w:fldChar w:fldCharType="${kind}"/></w:r>`;
function fixture({ retained = false, extra = '', media = Buffer.alloc(0), separate, end } = {}) {
  const body = `<w:p>${retained ? control('begin') + '<w:r><w:instrText> QUOTE _x0001_ </w:instrText></w:r>' : ''}<w:bookmarkStart w:id="7" w:name="${name}"/>`
    + (retained ? control('separate', separate) : '') + drawing + extra + (retained ? control('end', end) : '') + '<w:bookmarkEnd w:id="7"/></w:p>';
  const bytes = docx(body, { extra: { 'word/media/empty.png': media }, rels: [['img', R + 'image', 'media/empty.png', false]] });
  const originalSha256 = 'a'.repeat(64), field = { sourceId: 'f', sourceKind: 'cached-picture', fieldType: 35, depth: 0, beginCp: 11, separatorCp: 20, endCp: 22,
    cachedResultCpRange: [21, 22], originalSha256, mappingStatus: 'mapped', currentViewAdmission: 'accepted', locator: { kind: 'doc-binary-field', beginCp: 11 },
    picture: { status: 'ready', mediaType: 'image/png', sha256: digest, byteLength: pixels.length, payloadBase64: pixels.toString('base64'), width: 2, height: 3,
      provenance: { stream: 'Data', picLocation: 100, displayRole: { status: 'verified', role: 'primary-display-pib' } } } };
  const mapping = { name, sourceKind: 'cached-picture', fieldSourceId: 'f', beginCp: 11, endCpExclusive: 23, pictureSha256: digest, picLocation: 100 };
  return { bytes, field, mapping, original: { legacy: { originalSha256, fieldEvidence: { entries: [field] } },
    preparation: { schema: 'doc-field-bookmarks-v1', status: 'prepared', originalSha256, preparedSha256: 'b'.repeat(64), mapping: [mapping] } } };
}
for (const retained of [false, true]) test(`归一化的零字节媒体由唯一原始字段恢复，保留完整 QUOTE 域：${retained}`, async () => {
  const { bytes, original } = fixture({ retained }), originalGraph = await buildGraph(bytes, { origin: 'normalized' });
  const graph = await buildGraph(bytes, { origin: 'normalized', original }), [obj] = objectsOf(graph, 'picture'), [before] = objectsOf(originalGraph, 'picture');
  assert.deepEqual(graph.originalFieldBindings.rejected, []);
  assert.equal(graph.originalFieldBindings.bindings.length, 1);
  assert.deepEqual(obj.attributes.image.source, { field: 'f', backend: 'sharp' });
  assert.equal(obj.attributes.image.sourceSha256, digest);
  assert.equal(obj.attributes.normalizedFieldBinding.pictureSha256, digest);
  assert.deepEqual(obj.locator.nodePath, before.locator.nodePath);
  assert.equal((await sourceXmlOf(bytes, [obj])).get(obj), (await sourceXmlOf(bytes, [before])).get(before));
  assert.ok(graph.issues.some(issue => issue.code === 'STATIC_IMAGE_UNAVAILABLE'));
});

for (const [label, options, change] of [
  ['额外文字', { extra: '<w:r><w:t>outside</w:t></w:r>' }], ['多个图片', { extra: drawing }], ['已有图像', { media: pixels }],
  ['角色未证实', {}, f => { f.field.picture.provenance.displayRole.status = 'unverified'; }], ['摘要不符', {}, f => { f.mapping.pictureSha256 = 'f'.repeat(64); }],
  ['偏移不是整数', {}, f => { f.mapping.picLocation = true; }], ['隐藏的字段', {}, f => { f.field.currentViewAdmission = 'excluded'; }],
  ['不完整的载荷', {}, f => { f.field.picture.payloadBase64 += '*'; }], ['像素预算不足', {}],
  ...['separate', 'end'].flatMap(kind => ['<w:vanish/>', '<w:webHidden/>', '<w:specVanish/>', '<w:rStyle w:val="hidden"/>']
    .map(prop => [`未核验的 ${kind} 标记样式 ${prop}`, { retained: true, [kind]: prop }]))
]) test(`不发布图片绑定：${label}`, async () => {
  const f = fixture(options); change?.(f);
  const before = await buildGraph(f.bytes, { origin: 'normalized' });
  const graph = await buildGraph(f.bytes, { origin: 'normalized', original: f.original, limits: label === '像素预算不足' ? { maxImagePixels: 1 } : {} });
  assert.deepEqual(graph.originalFieldBindings.bindings, []);
  assert.ok(graph.originalFieldBindings.rejected.length);
  assert.deepEqual(graph.objects, before.objects); assert.deepEqual(graph.representations, before.representations);
});
for (const [label, change] of [
  ['类型不符', f => { f.attributes.fieldType = 'IF'; }], ['无缓存', f => { f.attributes.resultStatus = 'missing'; }],
  ['隐藏', f => { f.attributes.excludedFromDefault = true; }], ['分隔符定位错误', f => { f.attributes.markers[0].nodePath = [0, 0, 0]; }],
  ['跨 part', f => { f.attributes.sourceSpan.end.part = 'other.xml'; }], ['另有结果', f => { f.attributes.resultSourceIds.push('other'); }],
  ['嵌套字段', f => { f.attributes.nestedFieldSourceIds = ['other']; }], ['指令不完整', f => { f.attributes.uninterpretedInstructionSourceIds = ['other']; }],
  ['父对象缺失', f => { f.parentId = 'missing'; }],
]) test(`有标记的 QUOTE 保存结果必须唯一：${label}`, async () => {
  const { bytes, original } = fixture({ retained: true }), graph = await buildGraph(bytes, { origin: 'normalized' });
  change(objectsOf(graph, 'field')[0]);
  const before = structuredClone(graph.objects), added = { issues: [], representations: [] };
  const { report } = await restoreOriginalFields(await WordPackage.open(bytes, buildLimits()), { objects: graph.objects, byId: new Map(graph.objects.map(o => [o.sourceId, o])) },
    original, graph.source.sha256, buildLimits(), added);
  assert.equal(report.rejected[0].reason, 'picture-result-field-is-not-uniquely-bound'); assert.deepEqual(report.bindings, []);
  assert.deepEqual(graph.objects, before); assert.deepEqual(added.representations, []);
});
