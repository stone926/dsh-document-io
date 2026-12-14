import type { ToolDefinition, ToolRunContext } from '@deepseek-ai/dsh-tools';
import type { AdapterCaps } from '../config.js';
import type { WorkspaceServices } from '../workspace-services.js';

interface Generation {
  service: WorkspaceServices;
  caps: AdapterCaps;
  users: number;
  closing?: Promise<unknown>;
}

// Each tool invocation holds one coherent set of budgets, workers and caches
// from argument validation through publication. Idle generations close at once.
export class AdapterRuntime {
  private active: Generation;
  private readonly retiring = new Set<Generation>();

  constructor(service: WorkspaceServices, caps: AdapterCaps, private readonly onError: (error: unknown) => void) {
    this.active = { service, caps, users: 0 };
  }

  get caps() { return this.active.caps; }

  replace(service: WorkspaceServices, caps: AdapterCaps) {
    const previous = this.active;
    this.active = { service, caps, users: 0 };
    this.retiring.add(previous);
    if (!previous.users) void this.dispose(previous);
  }

  bind(run: (snapshot: Pick<Generation, 'service' | 'caps'>, input: unknown, exec: ToolRunContext) => Promise<unknown>): ToolDefinition['execute'] {
    return async (input, exec) => {
      const selected = this.active;
      selected.users++;
      try {
        return await run(selected, input, exec);
      } finally {
        selected.users--;
        if (selected.users === 0 && selected !== this.active) void this.dispose(selected);
      }
    };
  }

  private dispose(state: Generation) {
    return state.closing ??= Promise.resolve().then(() => state.service.close())
      .catch(this.onError).finally(() => this.retiring.delete(state));
  }

  async close() {
    await Promise.all([this.active, ...this.retiring].map(state => this.dispose(state)));
  }
}
