import type { Context } from '@deepseek-ai/cordis';
import type { ScopeKey } from '@deepseek-ai/dsh-scope';
import type { ToolDefinition, ToolRegistrationOptions } from '@deepseek-ai/dsh-tools';

export interface ToolRegistration {
  readonly definition: ToolDefinition;
  readonly when?: ToolRegistrationOptions['when'];
}
interface ToolLayer {
  readonly tools: { get(name: string): ToolRegistration | undefined };
  admits(name: string): boolean;
}
interface ToolLayers {
  readonly global: ToolLayer;
  peek(scope: ScopeKey | undefined): ToolLayer | undefined;
  chainLayers(scope: ScopeKey | undefined): ToolLayer[];
}

export function createToolRegistrationLookup(tools: Context['tools']) {
  const layers = (tools as unknown as { layers?: ToolLayers }).layers;
  if (!layers || typeof layers.peek !== 'function' || typeof layers.chainLayers !== 'function'
    || typeof layers.global?.tools?.get !== 'function' || typeof layers.global.admits !== 'function') {
    throw new TypeError('document-io: incompatible DSH tool registry; expected scoped layers');
  }
  const assertLayer = (layer: ToolLayer | undefined) => {
    if (layer && (typeof layer.tools?.get !== 'function' || typeof layer.admits !== 'function')) {
      throw new TypeError('document-io: incompatible DSH scoped tool layer');
    }
  };
  const checked = (name: string, registration: ToolRegistration | undefined) => {
    if (registration !== undefined && (!registration || registration.definition?.name !== name
      || (registration.when !== undefined && typeof registration.when !== 'function'))) {
      throw new TypeError('document-io: incompatible DSH tool registration');
    }
    return registration;
  };
  return {
    own(name: string, scope: ScopeKey) {
      const layer = layers.peek(scope);
      assertLayer(layer);
      return checked(name, layer?.tools.get(name));
    },
    resolve(name: string, scope: ScopeKey, exclude: (registration: ToolRegistration) => boolean): ToolRegistration | undefined {
      const chain = layers.chainLayers(scope);
      if (!Array.isArray(chain)) throw new TypeError('document-io: incompatible DSH tool scope chain');
      const own = layers.peek(scope);
      assertLayer(own);
      const included = (candidate: ToolRegistration | undefined) => {
        const registration = checked(name, candidate);
        return registration && !exclude(registration) ? registration : undefined;
      };
      let inherited = included(layers.global.tools.get(name));
      for (const layer of chain) {
        assertLayer(layer);
        if (layer === own) continue;
        const registration = included(layer.tools.get(name));
        if (registration) inherited = registration;
      }
      if (!chain.every(layer => layer.admits(name))) inherited = undefined;
      return included(own?.tools.get(name)) ?? inherited;
    },
  };
}
