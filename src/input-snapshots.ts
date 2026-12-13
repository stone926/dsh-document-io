import { rm } from 'node:fs/promises';
import { DocumentError } from './errors.js';
import type { Source, SourceSnapshot } from './service-types.js';

type Prepare = (signal?: AbortSignal) => Promise<SourceSnapshot>;

// Bindings are private to a workspace. A frozen source belongs to one read.
// Jobs link the staged file into their own directories and can outlive that read.
export class InputSnapshots {
  private readonly entries = new WeakMap<Source, SourceSnapshot | Prepare>();

  get(source: Source) {
    const entry = this.entries.get(source);
    return typeof entry === 'function' ? undefined : entry;
  }

  resolve(source: Source, signal?: AbortSignal) {
    const entry = this.entries.get(source);
    return typeof entry === 'function' ? entry(signal) : entry;
  }

  set(source: Source, snapshot: SourceSnapshot) { this.entries.set(source, snapshot); }
  delete(source: Source) { this.entries.delete(source); }

  async withLazyInput<T>(source: Source, hash: string, prepare: Prepare, work: () => Promise<T>) {
    if (this.entries.has(source)) return work();
    let pending: Promise<SourceSnapshot> | undefined;
    let snapshot: SourceSnapshot | undefined;
    const materialize = async (signal?: AbortSignal) => {
      snapshot = await prepare(signal);
      if (snapshot.hash !== hash) {
        throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'The staged input does not match its registered digest.');
      }
      return snapshot;
    };
    this.entries.set(source, signal => pending ??= materialize(signal));
    try {
      return await work();
    } finally {
      this.entries.delete(source);
      await pending?.catch(() => {});
      if (snapshot) await rm(snapshot.directory, { recursive: true, force: true });
    }
  }
}
