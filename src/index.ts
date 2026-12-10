import type { Context } from '@deepseek-ai/cordis';
import { isDeepStrictEqual } from 'node:util';
import { resolveConfig, type PartialDocumentConfig } from './config.js';
import { WorkspaceServices } from './workspace-services.js';
import { mountAdapters } from './host/mount.js';

export { Config } from './config.js';
export { mountAdapters } from './host/mount.js';

export const name = 'document-io';
export const inject = ['agents', 'tools', 'fs', 'systemPrompt'];

export function apply(ctx: Context, config: PartialDocumentConfig): void {
  const resolved = resolveConfig(config);
  const getOfficeProvider = (): unknown => (ctx.get as (name: string) => unknown)('officeKit');
  const services = new WorkspaceServices(resolved, { getOfficeProvider });
  ctx.on('internal/update', (candidate, next) => {
    const updated = resolveConfig(candidate);
    const { recoveryMode, ...settings } = updated;
    const { recoveryMode: _activeMode, ...activeSettings } = services.config;
    if (!isDeepStrictEqual(settings, activeSettings)) return next();
    services.config.recoveryMode = recoveryMode;
  });
  mountAdapters(ctx, services, resolved);
}
