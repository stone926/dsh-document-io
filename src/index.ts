import type { Context } from '@deepseek-ai/cordis';
import type { DocumentConfig } from './service-types.js';
import { WorkspaceServices } from './workspace-services.js';
import { mountAdapters } from './host/mount.js';
import { SetupManager } from './setup-manager.js';
import { resolveSetupHostOptions } from './setup-host.js';
import { createFiberTeardownCheck } from './fiber-lifecycle.js';

export { Config } from './config.js';
export { mountAdapters } from './host/mount.js';

export const name = 'document-io';
export const inject = ['agents', 'tools', 'fs', 'systemPrompt'];

function createSetupManager(ctx: Context, config: Partial<DocumentConfig>): SetupManager {
  return new SetupManager({
    ...resolveSetupHostOptions(ctx),
    pythonSource: config.runtime?.pythonSource,
    uvPath: config.runtime?.uvPath,
    legacyPythonPath: config.pythonPath,
    network: {
      proxy: config.runtime?.proxyUrl,
      caFile: config.runtime?.caFile,
      offline: config.runtime?.offline,
    },
  });
}

function serviceConfig(config: Partial<DocumentConfig>): Partial<DocumentConfig> {
  return {
    ...config,
    maxLines: config.readLimit,
    maxLineChars: config.readMaxLineLength,
    maxOutputBytes: config.readMaxBytes,
  };
}

export async function apply(ctx: Context, config: Partial<DocumentConfig>): Promise<void> {
  const getOfficeProvider = (): unknown => (ctx.get as (name: string) => unknown)('officeKit');
  const setup = createSetupManager(ctx, config);
  const setupRemote = ctx.inject(['typert'], async remote => {
    const isFiberTearingDown = createFiberTeardownCheck(remote.fiber);
    const { registerSetupRemote } = await import('./setup-remote.js');
    if (!isFiberTearingDown()) {
      registerSetupRemote(remote, setup);
    }
  });
  ctx.effect(() => () => setup.close(), 'document-io.setup');
  mountAdapters(ctx, new WorkspaceServices(serviceConfig(config), { getOfficeProvider }, setup), config);
  await setupRemote.await();
}
