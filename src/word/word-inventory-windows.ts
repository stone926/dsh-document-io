import { DocumentError } from '../errors.js';
import type { BoundResource, ResourceState, TextResource } from '../resource-types.js';
import { loadLines, storeLines } from '../stored-lines.js';
import type { WordResources } from './word-resources.js';
import type { JsonLineWindow } from '../virtual-json-lines.js';

export type WordInventoryRoute = 'index.txt' | 'meta/objects/index.txt' | 'issues.txt' | 'meta/report.json';
export function wordInventoryRoute(route: string): route is WordInventoryRoute {
  return route === 'index.txt' || route === 'meta/objects/index.txt' || route === 'issues.txt' || route === 'meta/report.json';
}

export class WordInventoryWindows {
  constructor(private readonly word: WordResources) {}

  private async ensure(bound: BoundResource, route: WordInventoryRoute): Promise<ResourceState> {
    const { registry, owner } = this.word;
    const state = await this.word.ensureGraph(bound);
    if (state.word?.inventoryWindows?.[route]) return state;
    return owner.flights.run(`${state.mount}:word-inventory:${route}`, async signal => {
      const current = await registry.load(state.mount, signal);
      if (current.word?.inventoryWindows?.[route]) return current;
      const leaf = await this.word.resource({ ...bound, useStableAlias: undefined, args: { ...bound.args, signal } }, route);
      const graph = leaf.state.word!.graphArtifact!;
      const { raw: _raw, lines, ...view } = leaf.resource;
      const storedLines = await storeLines(registry, current, lines, signal);
      const artifact = await registry.putBytes(current, Buffer.from(JSON.stringify({ graph, route, key: current.key, view: { ...view, lines: [], storedLines } })), 'json');
      await this.word.current(bound, 'inventory-window-publish', signal);
      return registry.locked(current.mount, latest => {
        if (latest.word?.graphArtifact !== graph) throw new DocumentError('DOCUMENT_RESOURCE_SOURCE_CHANGED', 'Word inventory changed during indexing.');
        (latest.word!.inventoryWindows ??= {})[route] ??= artifact;
        return latest;
      }, signal);
    }, bound.args.signal);
  }

  async read(bound: BoundResource, route: WordInventoryRoute, window: JsonLineWindow) {
    const state = await this.ensure(bound, route);
    const { registry } = this.word;
    const artifact = state.word!.inventoryWindows![route]!;
    if (!/^[a-f0-9]{64}\.json$/.test(artifact)) throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Invalid Word inventory index identity.');
    const index = JSON.parse((await registry.bytes(state, artifact)).toString()) as { graph: string; route: string; key: string; view: TextResource };
    const { graph, view } = index;
    if (graph !== state.word!.graphArtifact || index.key !== state.key || index.route !== route || !view.storedLines) {
      throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'Word inventory index belongs to a different view.');
    }
    await registry.verifyBytes(state, graph);
    const lines = await loadLines(registry, state, view.storedLines, window.offset, window.limit, bound.args.signal, window.maxBytes);
    return { state, resource: { ...view, lines, lineWindow: { start: window.offset, total: view.storedLines.total } } };
  }
}
