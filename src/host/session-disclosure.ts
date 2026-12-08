import type { Context } from '@deepseek-ai/cordis';

interface SessionLike {
  header?: { id?: string };
}

interface AgentLike {
  session?: SessionLike;
}

interface SessionEventLike {
  type?: string;
  surfaceOp?: string | { op?: string };
}

interface DynamicEventContext {
  on(event: string, listener: (...args: unknown[]) => unknown): () => void;
}

const COMPACTION_EVENT_TYPES = new Set([
  'compaction/start',
  'compaction/end',
  'compaction/prune',
  'compaction/summary',
]);

const RESET_AGENT_SOURCES = new Set(['compact', 'clear', 'resume']);

function extractSession(target: unknown): SessionLike | undefined {
  if (!target || typeof target !== 'object') return undefined;
  const candidate = target as AgentLike & SessionLike;
  if (candidate.session && typeof candidate.session === 'object') return candidate.session;
  return candidate;
}

function sessionIdOf(target: unknown): string | undefined {
  const id = extractSession(target)?.header?.id;
  return typeof id === 'string' && id.length > 0 ? id : undefined;
}

export function routeDisclosureBasis(route: string): string {
  if (route.startsWith('recalculated/')) return 'recalculated';
  if (route.startsWith('review/')) return 'review';
  if (route.startsWith('binary/')) return 'binary';
  return '';
}

export function isCompactionSessionEvent(event: unknown): boolean {
  if (!event || typeof event !== 'object') return false;
  const record = event as SessionEventLike;
  if (typeof record.type === 'string' && COMPACTION_EVENT_TYPES.has(record.type)) return true;
  if (record.surfaceOp && typeof record.surfaceOp === 'object' && record.surfaceOp.op === 'replace') return true;
  return false;
}

export class SessionDisclosureTracker {
  private readonly byId = new Map<string, Set<string>>();
  private readonly byObject = new WeakMap<object, Set<string>>();

  private key(mount: string, version: number | undefined, route: string): string {
    return `${mount}\0${version ?? 0}\0${routeDisclosureBasis(route)}`;
  }

  private bucket(target: unknown, create: boolean): Set<string> | undefined {
    const id = sessionIdOf(target);
    if (id !== undefined) {
      let set = this.byId.get(id);
      if (!set && create) {
        set = new Set<string>();
        this.byId.set(id, set);
      }
      return set;
    }
    const obj = extractSession(target) ?? (target && typeof target === 'object' ? target : undefined);
    if (!obj) return undefined;
    let set = this.byObject.get(obj);
    if (!set && create) {
      set = new Set<string>();
      this.byObject.set(obj, set);
    }
    return set;
  }

  shouldDisclose(agent: unknown, mount: string, version: number | undefined, route: string): boolean {
    if (!agent || typeof agent !== 'object') return true;
    const set = this.bucket(agent, false);
    return !set || !set.has(this.key(mount, version, route));
  }

  markDisclosed(agent: unknown, mount: string, version: number | undefined, route: string): void {
    if (!agent || typeof agent !== 'object') return;
    const set = this.bucket(agent, true);
    if (set) set.add(this.key(mount, version, route));
  }

  resetSession(target: unknown): void {
    const id = sessionIdOf(target);
    if (id !== undefined) this.byId.delete(id);
    const obj = extractSession(target);
    if (obj) this.byObject.delete(obj);
    if (target && typeof target === 'object') this.byObject.delete(target);
  }

  clear(): void {
    this.byId.clear();
  }

  attach(ctx: Context): void {
    const events = ctx as unknown as DynamicEventContext;
    events.on('session/event', (session, event) => {
      if (isCompactionSessionEvent(event)) this.resetSession(session);
    });
    events.on('session/disposed', session => {
      this.resetSession(session);
    });
    events.on('agent/created', payload => {
      if (!payload || typeof payload !== 'object') return;
      const { agent, source } = payload as { agent?: unknown; source?: string };
      if (typeof source === 'string' && RESET_AGENT_SOURCES.has(source)) this.resetSession(agent);
    });
    events.on('agent/disposed', payload => {
      if (!payload || typeof payload !== 'object') return;
      const { agent } = payload as { agent?: unknown };
      this.resetSession(agent);
    });
  }
}
