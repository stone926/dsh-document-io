import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { memoryFailure } from './errors.js';

interface PackageMetadata { name?: string; version?: string; optionalDependencies?: Record<string, string> }

export async function resolvedPackage(name: string, entry: string) {
  let directory = dirname(entry);
  for (let step = 0; step < 8; step++) {
    try {
      const metadata: PackageMetadata = JSON.parse(await readFile(join(directory, 'package.json'), 'utf8'));
      if (metadata.name === name && typeof metadata.version === 'string') return { entry, directory, metadata, version: metadata.version };
    } catch (error) {
      const exhausted = memoryFailure(error);
      if (exhausted) throw exhausted;
    }
    const parent = dirname(directory);
    if (parent === directory) break;
    directory = parent;
  }
}

export async function packageEntryIdentity(entry: string) {
  return createHash('sha256').update(await readFile(entry)).digest('hex');
}
