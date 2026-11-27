import type { Context } from '@deepseek-ai/cordis';
import type { DocumentConfig } from './service-types.js';
import { WorkspaceServices } from './workspace-services.js';
import { mountAdapters } from './host/mount.js';

export { Config } from './config.js';
export { mountAdapters } from './host/mount.js';

export const name = 'document-io';
export const inject = ['agents', 'tools', 'fs', 'systemPrompt'];

function serviceConfig(config: Partial<DocumentConfig>): Partial<DocumentConfig> {
  return {
    ...config,
    maxLines: config.readLimit,
    maxLineChars: config.readMaxLineLength,
    maxOutputBytes: config.readMaxBytes,
  };
}

export function apply(ctx: Context, config: Partial<DocumentConfig>): void {
  const getOfficeProvider = (): unknown => (ctx.get as (name: string) => unknown)('officeKit');
  mountAdapters(ctx, new WorkspaceServices(serviceConfig(config), { getOfficeProvider }), config);
}
