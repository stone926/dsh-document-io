import { addressedDigest, addressedName } from '../addressed-files.js';
import { readPackedRange, storeBufferPacks } from '../artifact-packs.js';
import { eachBounded, FILE_TASKS } from '../bounded-tasks.js';
import { aborted, DocumentError } from '../errors.js';
import { imageExtension } from '../image/image-delivery.js';
import { pictureScanCheckpoint, preparedPictures } from '../image/picture-resources.js';
import { hash, type ResourceRegistry } from '../resource-registry.js';
import type { ResourceState } from '../resource-types.js';

const PACK_BYTES = 4 * 1024 * 1024;
const PACK_SUFFIX = 'pptimg';

export async function presentationPictures(artifacts: Record<string, Buffer>, signal?: AbortSignal) {
  const pictures = preparedPictures(artifacts);
  const images = new Map<string, Buffer>(), names = new Map<Buffer, string>();
  const checkpoint = pictureScanCheckpoint(signal);
  for (const picture of pictures) {
    aborted(signal);
    if (!picture.image) continue;
    let name = names.get(picture.image);
    if (!name) {
      const pending = checkpoint(picture.image.length);
      if (pending) await pending;
      name = addressedName(picture.image, imageExtension(picture.mimeType ?? 'image/png'));
      names.set(picture.image, name);
      images.set(name, picture.image);
    }
    picture.artifact = name;
    picture.imageHash = addressedDigest(name)!;
    delete picture.image;
  }
  return { pictures, images };
}

export async function storePresentationPictures(registry: ResourceRegistry, state: ResourceState,
  images: ReadonlyMap<string, Buffer>, signal: AbortSignal,
): Promise<void> {
  const limit = Math.min(PACK_BYTES, registry.maxBytes);
  const blocks: [string, Buffer][] = [], standalone: [string, Buffer][] = [];
  for (const entry of images) {
    if (state.presentationPictures?.[entry[0]]) continue;
    (entry[1].length > limit ? standalone : blocks).push(entry);
  }
  await eachBounded(standalone, FILE_TASKS, async ([name, image]) => {
    aborted(signal);
    await registry.putBytes(state, image, name.slice(65));
  });
  if (!blocks.length) return;
  const locations = await storeBufferPacks(registry, state, blocks, PACK_SUFFIX, limit, signal);
  Object.assign(state.presentationPictures ??= {}, Object.fromEntries(locations));
}

export async function readRegisteredImage(registry: ResourceRegistry, state: ResourceState,
  artifact: string, imageHash: string | undefined, signal?: AbortSignal, images?: ReadonlyMap<string, Buffer>,
) {
  const range = state.presentationPictures?.[artifact];
  const memory = images?.get(artifact);
  const mismatch = () => new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Published image bytes do not match their digest.');
  if (range && !memory) {
    if (!imageHash || imageHash !== addressedDigest(artifact)) throw mismatch();
    if (range.bytes > registry.maxBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Resource artifact exceeds its budget.');
    try {
      return await readPackedRange({ directory: mount => registry.directory(mount), maxBytes: PACK_BYTES }, state,
        { ...range, sha256: imageHash }, PACK_SUFFIX, signal);
    } catch (error) {
      if (['ENOENT', 'DOCUMENT_WORKER_PROTOCOL'].includes((error as NodeJS.ErrnoException).code ?? '')) throw mismatch();
      throw error;
    }
  }
  const bytes = memory ?? await registry.bytes(state, artifact);
  if (hash(bytes) !== imageHash) throw mismatch();
  aborted(signal);
  return bytes;
}
