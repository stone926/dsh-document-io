import { mkdir } from 'node:fs/promises';
import { join } from 'node:path';
import { after } from 'node:test';
import { DEFAULT_CONFIG } from '../../dist/config.js';
import { abortError } from '../../dist/errors.js';
import { OfficeWorker } from '../../dist/office/office-worker-client.js';
import { PdfWorker } from '../../dist/pdf/pdf-worker-client.js';
import { ReaderThread } from '../../dist/reader-thread.js';
import { WordReader } from '../../dist/word/word-reader.js';
import { XlsxReader } from '../../dist/xlsx/xlsx-reader.js';
import { removeTemporaryWorkspace, workspaceTemporary } from '../workspace-temporary.js';

function isDefaultConfig(config) {
  if (!config || typeof config !== 'object') return true;
  for (const [key, value] of Object.entries(config)) {
    if (value === undefined) continue;
    if (!Object.hasOwn(DEFAULT_CONFIG, key) || DEFAULT_CONFIG[key] !== value) return false;
  }
  return true;
}

/**
 * Returns intra-file test concurrency: `solo` when running a single file
 * directly, or the bounded value from `DOCIO_TEST_INTRA_CONCURRENCY` when the
 * multi-file test runner already schedules files across CPU cores.
 */
export function suiteConcurrency(solo = 4) {
  const override = Number(process.env.DOCIO_TEST_INTRA_CONCURRENCY);
  if (Number.isSafeInteger(override) && override >= 1) return Math.min(solo, override);
  return solo;
}

function createWorkerClientPool(maxSize, factory) {
  const entries = [];
  let closed = false;

  function pick() {
    let selected;
    for (const entry of entries) {
      if (entry.busy === 0) return entry;
      if (!selected || entry.busy < selected.busy) selected = entry;
    }
    if (entries.length < maxSize) {
      const entry = { worker: factory(), busy: 0 };
      entries.push(entry);
      return entry;
    }
    return selected;
  }

  return {
    handle() {
      return {
        get generation() {
          let total = 0;
          for (const entry of entries) total += entry.worker.generation ?? 0;
          return total;
        },
        get cleanupFailure() {
          for (const entry of entries) {
            if (entry.worker.cleanupFailure) return entry.worker.cleanupFailure;
          }
          return null;
        },
        async request(op, data, options) {
          if (closed) throw new Error('Suite worker pool has been disposed.');
          const entry = pick();
          entry.busy++;
          try {
            return await entry.worker.request(op, data, options);
          } finally {
            entry.busy--;
          }
        },
        async dispose() {},
      };
    },
    async dispose() {
      closed = true;
      const active = entries.splice(0, entries.length);
      await Promise.allSettled(active.map(entry => entry.worker.dispose()));
    },
  };
}

const WORD_READER_METHODS = [
  'fingerprint',
  'build',
  'body',
  'evidence',
  'diagram',
  'preview',
  'parts',
  'sourceXml',
];

function createWordReaderPool(maxSize, factory) {
  const entries = [];
  let closed = false;

  function pick() {
    let selected;
    for (const entry of entries) {
      if (entry.busy === 0) return entry;
      if (!selected || entry.busy < selected.busy) selected = entry;
    }
    if (entries.length < maxSize) {
      const entry = { reader: factory(), busy: 0 };
      entries.push(entry);
      return entry;
    }
    return selected;
  }

  return {
    handle() {
      const proxy = { async dispose() {} };
      for (const method of WORD_READER_METHODS) {
        proxy[method] = async (...args) => {
          if (closed) throw new Error('Suite worker pool has been disposed.');
          const entry = pick();
          entry.busy++;
          try {
            return await entry.reader[method](...args);
          } finally {
            entry.busy--;
          }
        };
      }
      return proxy;
    },
    async dispose() {
      closed = true;
      const active = entries.splice(0, entries.length);
      await Promise.allSettled(active.map(entry => entry.reader.dispose()));
    },
  };
}

/**
 * Process-scoped lazy worker pool with strict per-test isolated workspaces.
 *
 * Must be created at module top level so `after()` attaches to the process root
 * suite. Every test gets its own child directory under one temp root, keeping
 * worker `ownedPath(root, ...)` confinement intact while reusing warm PDFium,
 * Office, Word, and Workbook workers across default-config tests (including
 * across all files running in the same sharded worker process).
 */
function createReaderThreadPool(maxSize) {
  const entries = [];
  const waiters = [];
  const owners = new Map();
  let closed = false;

  function wake() {
    while (waiters.length) {
      const free = entries.find(entry => !entry.busy);
      if (!free) return;
      const next = waiters.shift();
      next(free);
    }
  }

  function checkout(signal) {
    if (signal?.aborted) return Promise.reject(abortError());
    const free = entries.find(entry => !entry.busy);
    if (free) {
      free.busy = true;
      return Promise.resolve(free);
    }
    if (entries.length < maxSize) {
      const entry = { thread: new ReaderThread(DEFAULT_CONFIG), busy: true };
      entries.push(entry);
      return Promise.resolve(entry);
    }
    return new Promise((resolveEntry, rejectEntry) => {
      const onEntry = entry => {
        signal?.removeEventListener('abort', onAbort);
        entry.busy = true;
        resolveEntry(entry);
      };
      const onAbort = () => {
        const idx = waiters.indexOf(onEntry);
        if (idx >= 0) waiters.splice(idx, 1);
        rejectEntry(abortError());
      };
      signal?.addEventListener('abort', onAbort, { once: true });
      waiters.push(onEntry);
    });
  }

  return {
    handle() {
      return {
        async acquire(url, limits, signal, key) {
          if (closed) throw new Error('Suite worker pool has been disposed.');
          const entry = await checkout(signal);
          try {
            const worker = await entry.thread.acquire(url, limits, signal, key);
            owners.set(worker, entry);
            return worker;
          } catch (error) {
            entry.busy = false;
            wake();
            throw error;
          }
        },
        async release(worker, usedBytes) {
          const entry = owners.get(worker);
          if (!entry) return;
          owners.delete(worker);
          try {
            await entry.thread.release(worker, usedBytes);
          } finally {
            entry.busy = false;
            wake();
          }
        },
        async dispose() {},
      };
    },
    async dispose() {
      closed = true;
      const active = entries.splice(0, entries.length);
      owners.clear();
      await Promise.allSettled(active.map(entry => entry.thread.dispose()));
    },
  };
}

export function createSuiteWorkerPool(
  prefix = 'docio-pool-',
  { pdf = 4, office = 4, word = 4, xlsx = 4, ebook = 4 } = {},
) {
  const maxPdf = suiteConcurrency(pdf);
  const maxOffice = suiteConcurrency(office);
  const maxWord = suiteConcurrency(word);
  const maxXlsx = suiteConcurrency(xlsx);
  const maxEbook = suiteConcurrency(ebook);

  let rootPromise;
  let pools;
  let caseId = 0;
  let retired = false;

  const pool = {
    async root() {
      return rootPromise ??= workspaceTemporary(prefix);
    },

    async workspace(suffix = '') {
      if (retired) return workspaceTemporary(prefix);
      const base = await pool.root();
      const safe = suffix ? `-${String(suffix).replace(/[^A-Za-z0-9_-]/g, '_')}` : '';
      const dir = join(base, `case-${++caseId}${safe}`);
      await mkdir(dir, { recursive: true });
      return dir;
    },

    async dependencies(config = {}) {
      if (retired || !isDefaultConfig(config)) return {};
      const base = await pool.root();
      pools ??= {};
      pools.pdf ??= createWorkerClientPool(maxPdf, () => new PdfWorker(DEFAULT_CONFIG, base));
      pools.office ??= createWorkerClientPool(maxOffice, () => new OfficeWorker(DEFAULT_CONFIG, base));
      pools.xlsx ??= createWorkerClientPool(maxXlsx, () => new XlsxReader(DEFAULT_CONFIG));
      pools.word ??= createWordReaderPool(maxWord, () => new WordReader(DEFAULT_CONFIG));
      pools.ebook ??= createReaderThreadPool(maxEbook);
      return {
        pdfTextWorker: pools.pdf.handle(),
        rendererWorker: pools.pdf.handle(),
        officeWorker: pools.office.handle(),
        workbookWorker: pools.xlsx.handle(),
        wordReader: pools.word.handle(),
        ebookThread: pools.ebook.handle(),
      };
    },

    ebookThread() {
      if (retired) return undefined;
      pools ??= {};
      pools.ebook ??= createReaderThreadPool(maxEbook);
      return pools.ebook.handle();
    },

    async dispose() {
      retired = true;
      const activePools = pools;
      const activeRoot = rootPromise;
      pools = undefined;
      rootPromise = undefined;
      if (activePools) {
        await Promise.allSettled(Object.values(activePools).map(entry => entry.dispose()));
      }
      if (activeRoot) {
        const dir = await activeRoot.catch(() => undefined);
        if (dir) await removeTemporaryWorkspace(dir);
      }
    },
  };

  after(() => pool.dispose());
  return pool;
}

export const sharedWorkers = createSuiteWorkerPool('docio-shared-pool-', {
  pdf: 4,
  office: 4,
  word: 4,
  xlsx: 4,
});
