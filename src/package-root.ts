import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const distRootUrl = new URL('./', import.meta.url);
export const distRoot = dirname(fileURLToPath(import.meta.url));
export const distUrl = (relativePath: string) => new URL(relativePath, distRootUrl);
export const packageRoot = resolve(distRoot, '..');
export const packagePath = (...parts: string[]) => resolve(packageRoot, ...parts);
