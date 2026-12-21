import type { ServiceArgs } from '../service-types.js';
import type { WorkspaceServices } from '../workspace-services.js';
import { documentPageCount } from '../view/resources.js';

/**
 * Best-effort page/slide/layout count for one bound source. Formats that bind
 * pages from a reading unit answer after seeding the first unit; a source that
 * cannot expose a count is left to the normal renderer/export validation.
 */
export async function documentPageCountFor(
  service: WorkspaceServices,
  input: ServiceArgs & { workspace: string },
  signal?: AbortSignal,
): Promise<number | undefined> {
  if (typeof service.withReading !== 'function') return undefined;
  try {
    return await service.withReading(input, documentPageCount);
  } catch (error) {
    if (signal?.aborted) signal.throwIfAborted();
    return undefined;
  }
}
