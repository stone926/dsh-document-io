import { basename, dirname, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const currentDir = dirname(fileURLToPath(import.meta.url));
export const distRoot = basename(currentDir) === 'chunks' ? dirname(currentDir) : currentDir;
export const distRootUrl = pathToFileURL(`${distRoot}/`);
export const distUrl = (relativePath: string) => new URL(relativePath, distRootUrl);
export const packageRoot = resolve(distRoot, '..');
export const packagePath = (...parts: string[]) => resolve(packageRoot, ...parts);
