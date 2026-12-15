import { createHash } from 'node:crypto';
import { constants } from 'node:fs';
import { copyFile, link, lstat, mkdir, mkdtemp, open, rm } from 'node:fs/promises';
import type { FileHandle } from 'node:fs/promises';
import { join, toNamespacedPath } from 'node:path';
import { DocumentError } from '../errors.js';

export const PDF_NATIVE_ARTIFACTS = { view: 'reading.txt', raw: 'raw.json', pageIndex: 'page-index.json',
  sourceMap: 'source-map.json', diagnostics: 'diagnostics.json', manifest: 'manifest.json' } as const;

type ArtifactName = typeof PDF_NATIVE_ARTIFACTS[keyof typeof PDF_NATIVE_ARTIFACTS];
interface ArtifactFile { file?: FileHandle; hash: ReturnType<typeof createHash>; bytes: number }
const names = Object.values(PDF_NATIVE_ARTIFACTS);
const unsupportedLink = new Set(['ENOTSUP', 'EOPNOTSUPP', 'ENOSYS', 'EPERM', 'EACCES', 'EXDEV', 'EINVAL']);

function outputExists() {
  return new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Native PDF artifact output must be fresh.', { stage: 'pdf-text' });
}

export class PdfNativeArtifacts {
  private readonly files = new Map<ArtifactName, ArtifactFile>();
  private readonly published: string[] = [];
  private total = 0;

  private constructor(private readonly output: string, private readonly stage: string,
    private readonly maxArtifactBytes: number, private readonly maxViewBytes: number) {}

  static async create(output: string, maxArtifactBytes: number, maxViewBytes: number) {
    await mkdir(output, { recursive: true, mode: 0o700 });
    for (const name of names) {
      const exists = await lstat(join(output, name)).catch((error: NodeJS.ErrnoException) => {
        if (error.code !== 'ENOENT') throw error;
        return undefined;
      });
      if (exists) throw outputExists();
    }
    const stage = await mkdtemp(toNamespacedPath(join(output, '.pdf-native-')));
    return new PdfNativeArtifacts(output, stage, maxArtifactBytes, maxViewBytes);
  }

  async append(name: ArtifactName, text: string) {
    if (!text) return;
    const bytes = Buffer.byteLength(text, 'utf8');
    const previous = this.files.get(name);
    if (this.total + bytes > this.maxArtifactBytes || name === PDF_NATIVE_ARTIFACTS.view && (previous?.bytes ?? 0) + bytes > this.maxViewBytes) {
      throw new DocumentError('DOCUMENT_TOO_LARGE', 'Complete native PDF artifacts exceed their byte budget.', { stage: 'pdf-text' });
    }
    const entry = previous ?? { file: await open(join(this.stage, name), 'wx', 0o600), hash: createHash('sha256'), bytes: 0 };
    this.files.set(name, entry);
    await entry.file!.writeFile(text, 'utf8');
    entry.bytes += bytes;
    entry.hash.update(text, 'utf8');
    this.total += bytes;
  }

  inventory() {
    return Object.fromEntries(Object.entries(PDF_NATIVE_ARTIFACTS).filter(([, path]) => path !== PDF_NATIVE_ARTIFACTS.manifest).map(([role, path]) => {
      const entry = this.files.get(path)!;
      return [role, { path, bytes: entry.bytes, sha256: entry.hash.copy().digest('hex') }];
    }));
  }

  private async close() {
    const outcomes = await Promise.allSettled(Array.from(this.files.values(), async entry => {
      await entry.file?.close();
      entry.file = undefined;
    }));
    const failure = outcomes.find(outcome => outcome.status === 'rejected');
    if (failure) throw failure.reason;
  }

  async publish() {
    await this.close();
    let useLinks = true;
    for (const name of names) {
      const source = join(this.stage, name);
      const target = join(this.output, name);
      try {
        if (useLinks) {
          try {
            await link(source, target);
          } catch (error) {
            if (!unsupportedLink.has((error as NodeJS.ErrnoException).code ?? '')) throw error;
            useLinks = false;
          }
        }
        if (!useLinks) await copyFile(source, target, constants.COPYFILE_EXCL);
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code === 'EEXIST') throw outputExists();
        throw error;
      }
      this.published.push(target);
    }
  }

  async dispose() {
    await this.close().catch(() => {});
    if (this.published.length !== names.length) {
      await Promise.allSettled(this.published.map(path => rm(path, { force: true })));
    }
    await rm(this.stage, { recursive: true, force: true }).catch(() => {});
  }
}
