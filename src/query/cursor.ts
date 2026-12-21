import { createHash } from 'node:crypto';
import type { TextQuery } from '../view/plan.js';

/** Version of the plan/cursor layout. A change invalidates old checkpoints with a clear message. */
export const QUERY_CURSOR_VERSION = 1;
export const QUERY_CURSOR_CAPACITY = 256;
export const QUERY_CURSOR_IDLE_MS = 30 * 60 * 1000;

/** Identity captured for one concrete source when the query was first frozen. */
export interface QuerySourceBinding {
  /** Concrete source path or canonical docio URI, used to resolve the source again. */
  path: string;
  isDocio: boolean;
  canonical: string;
  /** Host target key for files; canonical docio URI for resources. */
  key: string;
  /** Host file version observed at freeze time (when available). */
  version?: string;
  /** Document revision observed when the source was read; derived recipe changes bump it without a host file version change. */
  documentVersion?: number;
  /** A version-pinned docio address stays valid when the source gains newer versions. */
  versionPinned?: boolean;
  displayPath: string;
  /** Set when the source could not be bound; the branch is reported as failed in place. */
  bindError?: { code: string; message: string };
}

/** One concrete (branch, source) pair in frozen query order. */
export interface QueryCursorTask {
  branch: number;
  source: number;
}

export interface QueryCheckpoint {
  syntaxVersion: number;
  /** Canonical query spelling; the plan is rebuilt from it on resume. */
  query: string;
  workspace: string;
  sessionId: string;
  tasks: QueryCursorTask[];
  bindings: QuerySourceBinding[];
  /** Index into tasks of the branch that may continue; equals tasks.length at the end. */
  taskIndex: number;
  /** Legacy continuation for the current task (opaque, stored server-side). */
  subResume?: TextQuery;
  /** Limit supplied on the previous window; inherited when a resume omits limit. */
  limit?: number;
  /** Pattern expressions that matched no files when the list was frozen. */
  emptyExpressions?: string[];
  createdAt: number;
  lastUsedAt: number;
}

export type NewCheckpoint = Omit<QueryCheckpoint, 'createdAt' | 'lastUsedAt' | 'syntaxVersion'>;

/**
 * In-memory immutable checkpoint store keyed by an opaque short cursor token.
 * Entries are isolated by workspace/session identity at lookup and evicted by
 * capacity or idle time. File handles and source contents are never stored.
 */
export class QueryCursorStore {
  readonly #entries = new Map<string, QueryCheckpoint>();
  readonly #capacity: number;
  readonly #idleMs: number;

  constructor(capacity = QUERY_CURSOR_CAPACITY, idleMs = QUERY_CURSOR_IDLE_MS) {
    this.#capacity = capacity;
    this.#idleMs = idleMs;
  }

  #prune(now: number): void {
    for (const [token, entry] of this.#entries) {
      if (now - entry.lastUsedAt > this.#idleMs) this.#entries.delete(token);
    }
    while (this.#entries.size > this.#capacity) {
      let oldestToken: string | undefined;
      let oldest = Infinity;
      for (const [token, entry] of this.#entries) {
        if (entry.lastUsedAt < oldest) { oldest = entry.lastUsedAt; oldestToken = token; }
      }
      if (oldestToken === undefined) break;
      this.#entries.delete(oldestToken);
    }
  }

  create(state: NewCheckpoint, now = Date.now()): string {
    this.#prune(now);
    // Derive the token from the immutable checkpoint so replaying the same
    // cursor yields the same next cursor. Advancing changes the position (or
    // limit) and therefore yields a new token.
    const identity = JSON.stringify([
      state.query, state.workspace, state.sessionId, state.tasks, state.taskIndex,
      state.subResume ?? null, state.limit ?? null, state.emptyExpressions ?? [],
      state.bindings.map(binding => [binding.path, binding.canonical, binding.key, binding.version ?? null,
        binding.documentVersion ?? null, binding.bindError?.code ?? null]),
    ]);
    const token = createHash('sha256').update(identity).digest('base64url').slice(0, 12);
    if (this.#entries.has(token)) {
      const existing = this.#entries.get(token)!;
      existing.lastUsedAt = now;
      return token;
    }
    this.#entries.set(token, {
      ...state,
      syntaxVersion: QUERY_CURSOR_VERSION,
      createdAt: now,
      lastUsedAt: now,
    });
    return token;
  }

  get(token: string, now = Date.now()): QueryCheckpoint | undefined {
    if (typeof token !== 'string' || !/^[A-Za-z0-9_-]{8,64}$/u.test(token)) return undefined;
    const entry = this.#entries.get(token);
    if (!entry) return undefined;
    if (now - entry.lastUsedAt > this.#idleMs) {
      this.#entries.delete(token);
      return undefined;
    }
    entry.lastUsedAt = now;
    return entry;
  }

  delete(token: string): void {
    this.#entries.delete(token);
  }

  clear(): void {
    this.#entries.clear();
  }

  get size(): number {
    return this.#entries.size;
  }
}

/** Shared store for the plugin instance. Tests can use their own QueryCursorStore. */
export const queryCursors = new QueryCursorStore();
