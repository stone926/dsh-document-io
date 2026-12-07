import type { Context } from '@deepseek-ai/cordis';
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
  mountAdapters(ctx, new WorkspaceServices(resolved, { getOfficeProvider }), resolved);
}
