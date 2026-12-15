import { readdir, readFile, stat } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { dirname, join } from 'node:path';
import { memoryFailure } from '../errors.js';
import { packageEntryIdentity, resolvedPackage } from '../package-identity.js';

const require = createRequire(import.meta.url);
const nativeFiles = /\.(?:node|dll|dylib|so(?:\.\d+)*|wasm)$/i;

async function nativeIdentity(directory: string) {
  const files = await readdir(directory).catch(error => {
    const exhausted = memoryFailure(error);
    if (exhausted) throw exhausted;
    return [];
  });
  return Promise.all(files.filter(name => nativeFiles.test(name)).sort().map(async name => {
    const file = await stat(join(directory, name)).catch(error => {
      const exhausted = memoryFailure(error);
      if (exhausted) throw exhausted;
    });
    return [name, file?.size, file?.mtimeMs, file?.ctimeMs, file?.mode];
  }));
}

async function installedSharp() {
  try {
    const pkg = await resolvedPackage('sharp', require.resolve('sharp'));
    if (!pkg) return null;
    const requireFromSharp = createRequire(pkg.entry);
    const dependencies = await Promise.all(Object.keys(pkg.metadata.optionalDependencies ?? {}).sort().map(async name => {
      try {
        const file = requireFromSharp.resolve(`${name}/package`);
        const { version } = JSON.parse(await readFile(file, 'utf8')) as { version?: string };
        return { name, version, files: await nativeIdentity(join(dirname(file), 'lib')) };
      } catch (error) {
        const exhausted = memoryFailure(error);
        if (exhausted) throw exhausted;
      }
    }));
    const local = await nativeIdentity(join(pkg.directory, 'src', 'build', 'Release'));
    return { version: pkg.version, entry: await packageEntryIdentity(pkg.entry), dependencies: dependencies.filter(Boolean), local };
  } catch (error) {
    const exhausted = memoryFailure(error);
    if (exhausted) throw exhausted;
    return null;
  }
}

let installation: ReturnType<typeof installedSharp> | undefined;

export function sharpInstallationIdentity() {
  return installation ??= installedSharp().catch(error => { installation = undefined; throw error; });
}
