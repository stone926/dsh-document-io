import type { DocBinaryArtifacts } from './doc-binary-artifacts.js';
import type { DocBinaryConfig } from './doc-binary-source.js';
import type { DocFieldEntry } from './doc-fields-types.js';
import { encodeStaticPng, staticImageInput } from './office-static-png.js';
import { CachedWordPictureError, planCachedWordPicture } from './word-cached-picture.js';
import type { WordGraph, WordObject } from './word-types.js';

export async function publishDocFieldPicture(graph: WordGraph, object: WordObject, field: DocFieldEntry,
  output: DocBinaryArtifacts, config: DocBinaryConfig): Promise<void> {
  if (field.sourceKind !== 'cached-picture' || field.mappingStatus !== 'mapped' || field.currentViewAdmission !== 'accepted' || field.diagnostics.length) {
    throw new CachedWordPictureError('picture-field-not-admitted');
  }
  const picture = field.picture, role = picture?.provenance.displayRole;
  if (!picture || role?.status !== 'verified' || role.role !== 'primary-display-pib') {
    throw new CachedWordPictureError('picture-display-role-unverified');
  }
  const limits = { maxImagePixels: config.maxImagePixels ?? 16 * 1024 ** 2, maxImageDimension: config.maxImageDimension ?? 8192 };
  const { payload, plan } = await planCachedWordPicture(picture, config.maxWordPictureBytes ?? 16 * 1024 ** 2, limits, false);
  const input = await staticImageInput(payload, plan, limits.maxImagePixels, false);
  const pixels = await encodeStaticPng(input.open(), plan.width, plan.height, config.maxImageBytes ?? 32 * 1024 ** 2);
  const artifact = output.addPng(pixels, plan.width, plan.height, plan.provenance);
  const id = object.sourceId + ':original-field-preview';
  const provenance = { backend: 'original-doc-cached-picture', activation: 'none', sourceKind: 'cached-picture',
    originalSha256: field.originalSha256, sourceField: field.locator, pictureSha256: picture.sha256,
    pictureSource: picture.provenance, ...plan.provenance, normalizedCorrespondence: 'not-used' };
  graph.representations.push({ id, sourceId: object.sourceId, ownerId: object.sourceId, kind: 'static-image', role: 'preview',
    origin: 'deterministic-transform', status: 'ready', execution: 'ready', admission: 'accepted', sourceCoverage: 'accounted',
    correctness: 'not-independently-verified', visualMatch: 'not-verified', artifact, provenance });
  object.representationIds.unshift(id);
  Object.assign(object.attributes, { disposition: 'represented', image: artifact, originalField: field });
  object.locator.originalField = field.locator;
}
