import type {} from '@deepseek-ai/cordis-plugin-loader';
import type { Context } from '@deepseek-ai/cordis';
import { isDeepStrictEqual } from 'node:util';
import type { PartialDocumentConfig } from './config.js';
import { currentConfig, type LiveConfig } from './host/live-config.js';
import { WorkspaceServices } from './workspace-services.js';
import { mountLiveAdapters } from './host/mount.js';

export { Config } from './host/live-config.js';
export { Config as DocumentSchema } from './config.js';
export { mountAdapters } from './host/mount.js';

export const name = 'document-io';
export const inject = ['agents', 'tools', 'fs', 'systemPrompt'];

export function apply(ctx: Context, config: PartialDocumentConfig | LiveConfig): void {
  let resolved = currentConfig(config);
  const getOfficeProvider = (): unknown => (ctx.get as (name: string) => unknown)('officeKit');
  let services = new WorkspaceServices(resolved, { getOfficeProvider });
  const adapters = mountLiveAdapters(ctx, services, resolved);
  function update(candidate: PartialDocumentConfig | LiveConfig) {
    const updated = currentConfig(candidate);
    const { recoveryMode, ...settings } = updated;
    const { recoveryMode: _activeMode, ...activeSettings } = resolved;
    if (isDeepStrictEqual(settings, activeSettings)) {
      services.config.recoveryMode = recoveryMode;
    } else {
      services = new WorkspaceServices(updated, { getOfficeProvider });
      adapters.replace(services, updated);
    }
    config = candidate;
    resolved = updated;
  }
  ctx.on('internal/update', update);
  // Loader changes references in place and bypasses the ordinary update hook.
  ctx.on('loader/volatile-update', () => update(config));
}
