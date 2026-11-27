import { basename, dirname, isAbsolute, join, resolve } from 'node:path';
import type { Context } from '@deepseek-ai/cordis';
import type { SetupManagerOptions } from './setup-types.js';

export function resolveSetupHostOptions(ctx: Context): SetupManagerOptions {
  const homePath = ctx.get('dshHomePath') as unknown;
  const packages = ctx.get('pluginPackages') as unknown as { resolution?: { profileDir?: string; profilesDir?: string } } | undefined;
  const home = typeof homePath === 'function' ? (homePath as () => unknown)() : undefined;
  const options: SetupManagerOptions = { deployment: 'unknown' };
  if (typeof home !== 'string' || !isAbsolute(home)) return options;
  options.home = resolve(home);
  const resolution = packages?.resolution;
  const profileDir = resolution?.profileDir;
  const profilesDir = resolution?.profilesDir;
  const equal = (left: string, right: string) => process.platform === 'win32' ? left.toLowerCase() === right.toLowerCase() : left === right;
  if (typeof profileDir === 'string' && isAbsolute(profileDir) && typeof profilesDir === 'string' && isAbsolute(profilesDir)
    && equal(resolve(profilesDir), join(options.home, 'profiles')) && equal(dirname(resolve(profileDir)), resolve(profilesDir))) {
    options.profile = basename(resolve(profileDir));
  }
  return options;
}
