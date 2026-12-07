import { DEFAULT_CONFIG } from './config.js';
import type { DocBinaryConfig } from './doc-binary-source.js';
import type { DocFieldEntry } from './doc-fields-types.js';
import { CachedWordPictureError, cachedWordPictureArtifact } from './word-cached-picture.js';
import type { WordGraph, WordObject } from './word-types.js';

export async function publishDocFieldPicture(graph: WordGraph, object: WordObject, field: DocFieldEntry, config: DocBinaryConfig): Promise<void> {
  if (field.sourceKind !== 'cached-picture' || field.mappingStatus !== 'mapped' || field.currentViewAdmission !== 'accepted' || field.diagnostics.length) {
    throw new CachedWordPictureError('picture-field-not-admitted');
  }
  const picture = field.picture, role = picture?.provenance.displayRole;
  if (!picture || role?.status !== 'verified' || role.role !== 'primary-display-pib') {
    throw new CachedWordPictureError('picture-display-role-unverified');
  }
  const limits = { maxImagePixels: config.maxImagePixels ?? DEFAULT_CONFIG.maxImagePixels, maxImageDimension: config.maxImageDimension ?? DEFAULT_CONFIG.maxImageDimension };
  const { artifact, provenance: imageProvenance } = await cachedWordPictureArtifact(picture, field.sourceId, config.maxWordPictureBytes ?? config.maxImageBytes ?? DEFAULT_CONFIG.maxImageBytes, limits);
  const id = object.sourceId + ':original-field-preview';
  const provenance = { backend: 'original-doc-cached-picture', activation: 'none', sourceKind: 'cached-picture',
    originalSha256: field.originalSha256, sourceField: field.locator, pictureSha256: picture.sha256,
    pictureSource: picture.provenance, ...imageProvenance, normalizedCorrespondence: 'not-used' };
  graph.representations.push({ id, sourceId: object.sourceId, ownerId: object.sourceId, kind: 'static-image', role: 'preview',
    origin: 'deterministic-transform', status: 'ready', execution: 'ready', admission: 'accepted', sourceCoverage: 'accounted',
    correctness: 'not-independently-verified', visualMatch: 'not-verified', artifact, provenance });
  object.representationIds.unshift(id);
  Object.assign(object.attributes, { disposition: 'represented', image: artifact, originalField: field });
  object.locator.originalField = field.locator;
}
