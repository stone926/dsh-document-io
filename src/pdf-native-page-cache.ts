import { DEFAULT_CONFIG } from './config.js';
import type { PdfDeclarationSource } from './pdf-native-declaration-source.js';
import type { PdfNativeConfig } from './pdf-native-policy.js';
import { readerMemoryBytes } from './reader-thread.js';

type Index = () => PdfDeclarationSource;

async function parse(bytes: Uint8Array) {
  const { preparePdfDeclarations } = await import('./pdf-native-declaration-source.js');
  return preparePdfDeclarations(bytes);
}

// One serial PDF worker owns at most one index. Each call verifies the
// snapshot again and creates a new scan with its own font and stream budgets.
export class PdfPageCache {
  private entry?: { hash: string; index: Index };
  private idle?: NodeJS.Timeout;

  constructor(private readonly build: (bytes: Uint8Array) => Promise<Index | undefined> = parse) {}

  async open(bytes: Uint8Array, hash: string): Promise<PdfDeclarationSource | undefined> {
    clearTimeout(this.idle);
    if (this.entry?.hash !== hash) {
      this.entry = undefined;
      const index = await this.build(bytes);
      if (index) this.entry = { hash, index };
    }
    return this.entry?.index();
  }

  release(config: PdfNativeConfig) {
    if (!this.entry) return;
    const lifetime = config.workerIdleMs ?? DEFAULT_CONFIG.workerIdleMs;
    const threshold = config.pdfPageCacheMemoryMb ?? DEFAULT_CONFIG.pdfPageCacheMemoryMb;
    if (!lifetime || !threshold || readerMemoryBytes() >= threshold * 1024 ** 2) return this.clear();
    this.idle = setTimeout(() => this.clear(), lifetime);
    this.idle.unref();
  }

  clear() {
    clearTimeout(this.idle);
    this.entry = undefined;
  }
}
