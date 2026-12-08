import { createHash, randomBytes } from 'node:crypto';
import { link, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { addressedName, storeAddressed } from './addressed-files.js';
import { readArtifact } from './cache.js';
import { aborted, DocumentError } from './errors.js';
import { ResourcePayloads, resourceDigest, type PayloadLocator } from './resource-payloads.js';
import type { ImageResource, ResourceState } from './resource-types.js';
import { canonicalImageRoute, IMAGE_RESOURCE_LEAF_PATTERN, storedImageRoute } from './resource-uri.js';

const sha = (value: Uint8Array | string) => createHash('sha256').update(value).digest('hex');
const encoded = (value: unknown) => Buffer.from(JSON.stringify(value));
const mismatch = (message = 'Electronic book image evidence failed its content digest check.'): never => { throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', message); };
const enoent = (error: unknown) => (error as { code?: string })?.code === 'ENOENT';
const ebook = (format: string) => ['epub', 'azw3', 'mobi'].includes(format);
export const EBOOK_TEXT_BINDING_VERSION = 'ebook-reading-v20';
export const EBOOK_READING_REPRESENTATION = 'ebook-reading-v6';
const ebookImagePattern = new RegExp(String.raw`^body/figures/[1-9]\d*/${IMAGE_RESOURCE_LEAF_PATTERN}$`);
export const ebookImageRoute = (route: string) => ebookImagePattern.test(canonicalImageRoute(route));
export function verifyEbookImageRecipe(recipe: ImageResource) {
  if (!recipe || recipe.type !== 'image' || !recipe.digest) mismatch('Invalid electronic book image binding.');
  const { digest, ...body } = recipe;
  if (digest !== resourceDigest(body)) mismatch('Electronic book image recipe changed after publication.');
}
function withinBudget(bytes: Buffer, maxBytes: number) {
  if (bytes.length > maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Electronic book image evidence exceeds its byte budget.');
}
async function immutable(directory: string, name: string, bytes: Buffer, maxBytes: number, signal?: AbortSignal, validate?: () => Promise<void>) {
  withinBudget(bytes, maxBytes);
  aborted(signal); const temporary = `.ebook-image-${randomBytes(12).toString('hex')}`;
  try {
    await writeFile(join(directory, temporary), bytes, { flag: 'wx', mode: 0o600 });
    await validate?.(); aborted(signal);
    try { await link(join(directory, temporary), join(directory, name)); }
    catch (error) { if (!((error as { code?: string }).code === 'EEXIST')) throw error; if (!(await readArtifact(directory, name, maxBytes)).equals(bytes)) mismatch('Concurrent electronic book image publication disagrees with its immutable record.'); }
  } finally { await rm(join(directory, temporary), { force: true }); }
}
async function addressed(directory: string, bytes: Buffer, suffix: string, maxBytes: number, signal?: AbortSignal) {
  withinBudget(bytes, maxBytes); aborted(signal);
  const name = addressedName(bytes, suffix);
  await storeAddressed(directory, name, bytes);
  return name;
}
const content = (directory: string, value: unknown, suffix: string, maxBytes: number, signal?: AbortSignal) =>
  addressed(directory, encoded(value), `${suffix}.json`, maxBytes, signal);
async function readContent<T>(directory: string, name: string, suffix: string, maxBytes: number): Promise<T> {
  if (!new RegExp(`^[a-f0-9]{64}\\.${suffix}\\.json$`).test(name)) mismatch('Invalid electronic book image content pointer.');
  const bytes = await readArtifact(directory, name, maxBytes);
  if (sha(bytes) !== name.slice(0, 64)) mismatch();
  try { return JSON.parse(bytes.toString('utf8')) as T; } catch { return mismatch(); }
}
interface ImageBindings {
  schema: 'ebook-image-bindings-v1'; payload: string;
  header: Pick<ResourceState, 'version' | 'mount' | 'alias' | 'key' | 'source' | 'format' | 'recipe' | 'parserFingerprint' | 'sourcePageCount'>;
  images: Record<string, string>;
  texts: Record<string, PayloadLocator>;
}
export async function writeEbookImageBindings(directory: string, state: ResourceState, payload: string, maxBytes: number, signal?: AbortSignal, textPayloads = new Map<object, PayloadLocator | undefined>()): Promise<string | undefined> {
  if (!ebook(state.format)) return;
  const images: Record<string, string> = {}, texts: Record<string, PayloadLocator> = {};
  for (const [route, resource] of Object.entries(state.resources)) if (resource.type === 'text') {
    const pointer = textPayloads.get(resource);
    if (pointer) texts[route] = pointer;
  }
  const stored = new Map<string, string>();
  const verified = new WeakSet<object>();
  for (const [route, recipe] of Object.entries(state.resources)) if (ebookImageRoute(route) && recipe.type === 'image') {
    if (!verified.has(recipe)) {
      verifyEbookImageRecipe(recipe);
      verified.add(recipe);
    }
    let name = stored.get(recipe.digest!);
    if (name === undefined) {
      name = await content(directory, recipe, 'ebook-image-recipe', maxBytes, signal);
      stored.set(recipe.digest!, name);
    }
    images[route] = name;
  }
  const { version, mount, alias, key, source, format, recipe, parserFingerprint, sourcePageCount } = state;
  return content(directory, { schema: 'ebook-image-bindings-v1', payload, header: { version, mount, alias, key, source, format, recipe, parserFingerprint, sourcePageCount }, images, texts } satisfies ImageBindings, 'ebook-image-bindings', maxBytes, signal);
}
export async function readEbookTextBinding(directory: string, pointer: string, payload: string, mount: string, route: string, maxBytes: number, signal?: AbortSignal): Promise<ResourceState | undefined> {
  aborted(signal);
  const index = await readContent<ImageBindings>(directory, pointer, 'ebook-image-bindings', maxBytes);
  if (!index || index.schema !== 'ebook-image-bindings-v1' || index.payload !== payload || index.header?.mount !== mount || index.header.version !== 6 || !ebook(index.header.format) || !index.header.source || !index.header.recipe || typeof index.header.recipe.version !== 'string') mismatch('Invalid electronic book text index.');
  const bound = { ...index.header, resources: {}, pages: {}, failures: {},
    journal: { lines: [], references: [], alerts: [], processedUnits: 0, totalUnits: null, sealed: false } };
  if (index.header.recipe.version !== EBOOK_TEXT_BINDING_VERSION) return bound;
  if (!index.texts || typeof index.texts !== 'object') mismatch('Invalid electronic book text index.');
  if (!Object.hasOwn(index.texts, route)) return;
  const payloads = new ResourcePayloads(directory, maxBytes, signal);
  async function readText(path: string) {
    const locator = index.texts[path];
    if (!locator || typeof locator !== 'object' || typeof locator.payload !== 'string' ||
      locator.key !== undefined && typeof locator.key !== 'string' && !Number.isSafeInteger(locator.key)) return mismatch('Invalid electronic book text locator.');
    const resource = await payloads.load(locator.payload, locator.key) as import('./resource-types.js').TextResource;
    if (!resource || resource.type !== 'text' || !resource.digest) mismatch('Invalid electronic book text binding.');
    const { digest, ...body } = resource;
    if (digest !== resourceDigest(body)) mismatch('Electronic book text changed after publication.');
    return resource;
  }
  const resource = await readText(route);
  const resources = { [route]: resource };
  if (resource.ebookEvidence?.kind === 'section-meta') resources['data.json'] = await readText('data.json');
  aborted(signal);
  return { ...bound, resources };
}
export async function readEbookImageBinding(directory: string, pointer: string, payload: string, mount: string, route: string, maxBytes: number, signal?: AbortSignal): Promise<ResourceState> {
  aborted(signal);
  const index = await readContent<ImageBindings>(directory, pointer, 'ebook-image-bindings', maxBytes);
  if (!index || index.schema !== 'ebook-image-bindings-v1' || index.payload !== payload || index.header?.mount !== mount || index.header.version !== 6 || !ebook(index.header.format) || !index.header.source || !index.header.recipe || !index.images || typeof index.images !== 'object') mismatch('Invalid electronic book image index.');
  const pointerForRoute = index.images[storedImageRoute(index.images, canonicalImageRoute(route))];
  if (!pointerForRoute) throw new DocumentError('DOCUMENT_RESOURCE_NOT_FOUND', 'The image resource was not registered; use a returned reference.');
  const recipe = await readContent<ImageResource>(directory, pointerForRoute, 'ebook-image-recipe', maxBytes);
  verifyEbookImageRecipe(recipe); aborted(signal);
  return { ...index.header, resources: { [route]: recipe }, pages: {}, failures: {}, journal: { lines: [], references: [], alerts: [], processedUnits: 0, totalUnits: null, sealed: false } };
}
interface ImageResult {
  schema: 'ebook-image-result-v1'; key: string; recipeDigest: string; sourceHash: string; fingerprint: string;
  artifact: string; imageHash: string; width: number; height: number;
}
function resultKey(recipe: ImageResource, sourceHash: string, fingerprint: string) { verifyEbookImageRecipe(recipe); return sha(encoded([recipe.digest, sourceHash, fingerprint])); }
function validatePng(bytes: Buffer, recipe: ImageResource, imageHash: string, width: number, height: number) {
  if (!Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width < 1 || height < 1 || sha(bytes) !== imageHash || bytes.length < 24 || bytes.toString('hex', 0, 8) !== '89504e470d0a1a0a' || bytes.readUInt32BE(16) !== width || bytes.readUInt32BE(20) !== height || width !== recipe.metadata?.width || height !== recipe.metadata?.height) mismatch('Electronic book normalized image hash or dimensions changed.');
}
export async function loadEbookImageResult(directory: string, recipe: ImageResource, sourceHash: string, fingerprint: string, maxBytes: number, signal?: AbortSignal): Promise<{ image: Buffer; artifact: string; imageHash: string } | undefined> {
  const key = resultKey(recipe, sourceHash, fingerprint); aborted(signal);
  let pointer: { schema: string; key: string; result: string };
  try { pointer = JSON.parse((await readArtifact(directory, `ebook-image-${key}.json`, 4096)).toString('utf8')); }
  catch (error) { if (enoent(error)) return; if (error instanceof DocumentError) throw error; return mismatch('Invalid electronic book image cache pointer.'); }
  if (!pointer || pointer.schema !== 'ebook-image-cache-v1' || pointer.key !== key || typeof pointer.result !== 'string') mismatch('Electronic book image cache pointer has the wrong identity.');
  const result = await readContent<ImageResult>(directory, pointer.result, 'ebook-image-result', 4096);
  if (!result || result.schema !== 'ebook-image-result-v1' || result.key !== key || result.recipeDigest !== recipe.digest || result.sourceHash !== sourceHash || result.fingerprint !== fingerprint || !/^[a-f0-9]{64}$/.test(result.imageHash) || result.artifact !== `${result.imageHash}.png`) mismatch('Electronic book image cache result has the wrong identity.');
  const image = await readArtifact(directory, result.artifact, maxBytes); validatePng(image, recipe, result.imageHash, result.width, result.height); aborted(signal);
  return { image, artifact: result.artifact, imageHash: result.imageHash };
}
export async function publishEbookImageResult(directory: string, recipe: ImageResource, sourceHash: string, fingerprint: string, image: Buffer, maxBytes: number, validateSource: () => Promise<void>, signal?: AbortSignal) {
  const key = resultKey(recipe, sourceHash, fingerprint), imageHash = sha(image), width = recipe.metadata?.width ?? 0, height = recipe.metadata?.height ?? 0;
  validatePng(image, recipe, imageHash, width, height); await validateSource(); aborted(signal);
  const artifact = await addressed(directory, image, 'png', maxBytes, signal);
  const result = await content(directory, { schema: 'ebook-image-result-v1', key, recipeDigest: recipe.digest!, sourceHash, fingerprint, artifact, imageHash, width, height } satisfies ImageResult, 'ebook-image-result', 4096, signal);
  await immutable(directory, `ebook-image-${key}.json`, encoded({ schema: 'ebook-image-cache-v1', key, result }), 4096, signal, validateSource);
  return { image, artifact, imageHash };
}
