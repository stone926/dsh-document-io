import type { SourceChangeNotice, SourceDto } from '../resource-types.js';
import type { WorkspaceServices } from '../workspace-services.js';

export async function planReadWithChangeNotice<T>(
  service: WorkspaceServices,
  workspace: string,
  candidate: { source: SourceDto; sourceHash?: string },
  signal: AbortSignal,
  plan: (notice: SourceChangeNotice) => T | Promise<T>,
  verify: (value: T) => Promise<void>,
): Promise<T> {
  const { source: { mount, version }, sourceHash } = candidate;
  const registry = sourceHash && version !== undefined ? service.forWorkspace(workspace).resources.registry : undefined;
  if (registry && sourceHash) {
    const notice = await registry.readChangeNotice(mount, sourceHash, signal, version);
    if (notice) {
      const value = await plan(notice === 'history-help'
        ? { sourceChanged: true, versionHistoryHelp: true } : { sourceChanged: true });
      if (await registry.consumeReadChange(mount, sourceHash, signal, version, () => verify(value), notice)) return value;
    }
  }
  const value = await plan({});
  await verify(value);
  return value;
}
