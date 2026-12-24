import type { Context } from '@deepseek-ai/cordis';
import type { ScopeKey } from '@deepseek-ai/dsh-scope';
import type { ToolDefinition } from '@deepseek-ai/dsh-tools';

interface ToolLayer {
  candidate(name: string, scope: ScopeKey): unknown;
  admits(name: string): boolean;
}
interface ToolLayers {
  readonly global: ToolLayer;
  peek(scope: ScopeKey): ToolLayer | undefined;
  chainLayers(scope: ScopeKey): ToolLayer[];
}

// The public registry returns the selected root's entries. To replace a
// registration underneath our own wrapper (including a PTC binding), look
// through the same layers and live inclusions as ToolsService.registered.
export function createToolRegistrationLookup(tools: Context['tools']) {
  const service = tools as unknown as { layers?: ToolLayers; read<T>(fn: () => T): T };
  const { layers } = service;
  if (!layers || typeof service.read !== 'function' || typeof layers.peek !== 'function'
    || typeof layers.chainLayers !== 'function' || typeof layers.global?.candidate !== 'function') {
    throw new TypeError('document-io: incompatible DSH tool registry; expected scoped layers');
  }
  function candidate(layer: ToolLayer | undefined, name: string, scope: ScopeKey) {
    if (!layer) return;
    if (typeof layer.candidate !== 'function' || typeof layer.admits !== 'function') {
      throw new TypeError('document-io: incompatible DSH scoped tool layer');
    }
    const tool = layer.candidate(name, scope) as ToolDefinition | undefined;
    if (tool !== undefined && (tool?.name !== name || typeof tool.execute !== 'function')) {
      throw new TypeError('document-io: ambiguous or incompatible DSH tool registration for ' + name);
    }
    return tool;
  }
  return {
    own(name: string, scope: ScopeKey) {
      return service.read(() => candidate(layers.peek(scope), name, scope));
    },
    isNativeRoot(scope: ScopeKey): boolean {
      try {
        const selector = tools as unknown as {
          selectBaseRoot?: (target?: ScopeKey) => { constructor?: { name?: string } };
        };
        if (typeof selector.selectBaseRoot !== 'function') return false;
        return selector.selectBaseRoot(scope)?.constructor?.name === 'NativeToolRegistry';
      } catch {
        return false;
      }
    },
    resolve(name: string, scope: ScopeKey, exclude: (tool: ToolDefinition) => boolean) {
      return service.read(() => {
        const own = layers.peek(scope);
        const local = candidate(own, name, scope);
        if (local && !exclude(local)) return local;
        const chain = layers.chainLayers(scope);
        if (!chain.every(layer => layer.admits(name))) return;
        for (const layer of chain.slice().reverse()) {
          if (layer === own) continue;
          const tool = candidate(layer, name, scope);
          if (tool && !exclude(tool)) return tool;
        }
        const global = candidate(layers.global, name, scope);
        return global && !exclude(global) ? global : undefined;
      });
    },
  };
}
