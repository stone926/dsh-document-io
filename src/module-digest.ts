import type { Hash } from 'node:crypto';
import { readdir, readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { distRoot, distUrl } from './package-root.js';

export interface DistModuleSelection {
  /** Bundled worker entry files at dist/ root (hashed in both dev and prod). */
  entries?: readonly string[];
  /** Domain directories under dist/ recursively hashed for .js files in dev mode. */
  directories?: readonly string[];
  /** Shared root .js modules under dist/ hashed in dev mode. */
  rootFiles?: readonly string[];
}

async function collectJsFiles(directory: string, prefix: string): Promise<string[]> {
  let entries;
  try {
    entries = await readdir(directory, { withFileTypes: true });
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return [];
    throw error;
  }
  const files: string[] = [];
  for (const entry of entries) {
    const relative = prefix ? `${prefix}/${entry.name}` : entry.name;
    if (entry.isDirectory()) {
      files.push(...await collectJsFiles(join(directory, entry.name), relative));
    } else if (entry.isFile() && entry.name.endsWith('.js')) {
      files.push(relative);
    }
  }
  return files;
}

export async function hashDistModules(hash: Hash, selection: DistModuleSelection): Promise<void> {
  const candidates = new Set<string>();
  for (const entry of selection.entries ?? []) candidates.add(entry);
  for (const file of selection.rootFiles ?? []) candidates.add(file);
  for (const dir of selection.directories ?? []) {
    for (const file of await collectJsFiles(join(distRoot, dir), dir)) {
      candidates.add(file);
    }
  }
  const ordered = [...candidates].sort();
  for (let at = 0; at < ordered.length; at += 12) {
    const batch = ordered.slice(at, at + 12);
    const buffers = await Promise.all(batch.map(async relative => {
      try {
        return await readFile(distUrl(relative));
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code === 'ENOENT') return undefined;
        throw error;
      }
    }));
    batch.forEach((relative, index) => {
      const content = buffers[index];
      if (content) hash.update(`${relative}\0`).update(content);
    });
  }
}
