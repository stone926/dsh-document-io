import type { ResourceRegistry } from './resource-registry.js';
import type { ResourceState, TextResource } from './resource-types.js';
import type { ServiceArgs } from './service-types.js';
import { aborted } from './errors.js';
import { fail } from './resource-projection-utils.js';
import { isPrivateResourceMount, resourceUri } from './resource-uri.js';

export async function readVersionHistory(
  registry: ResourceRegistry,
  { source, format, signal }: ServiceArgs,
  alias: string,
  { offset, limit }: { offset: number; limit: number },
): Promise<{ state: ResourceState; resource: TextResource; version: number }> {
  if (isPrivateResourceMount(alias)) fail('INVALID_URI', 'Resources require their document alias.');
  const authorize = async (requestedVersion?: number) => {
    const { mount, version } = await registry.resolveVersion(alias, requestedVersion, signal);
    const state = await registry.load(mount, signal);
    aborted(signal);
    const registered = state.source.embedding?.root ?? state.source;
    if (state.alias !== alias || registered.sourceIdentity !== source.identity || registered.world !== (source.world ?? 'host-private')
      || state.format !== format || format === 'pdf' && state.source.scope !== (source.scope ?? 'host-private')) {
      fail('RESOURCE_ACCESS_DENIED', 'The resource belongs to a different filesystem source.');
    }
    return { state, version };
  };
  const authorized = await authorize();
  const { versions, total, currentVersion } = await registry.listVersions(alias, offset, limit, signal);
  const { state } = authorized.version === currentVersion ? authorized : await authorize(currentVersion);
  const live = await source.stat(signal);
  aborted(signal);
  if (live?.kind !== 'file' || (source.version !== undefined && live.version !== source.version)
    || (source.size !== undefined && live.size !== source.size)) {
    fail('SOURCE_CHANGED', 'The original file changed during the version history read. Read it again.');
  }
  if (offset > total + 1) fail('OFFSET_OUT_OF_RANGE', `Offset is beyond the ${total}-line selected view.`);

  const lines = versions.map(({ version, current }) => {
    const label = `Version ${version} (${current ? 'current' : 'historical'})`;
    const uri = resourceUri(alias, '', version).replace(/\/$/u, '');
    return `${label} ${uri}`;
  });
  return {
    state,
    version: currentVersion,
    resource: {
      type: 'text',
      lines,
      lineWindow: { start: offset, total },
      alerts: [],
      references: [],
    },
  };
}
