import type { WindowCandidate } from '../read-window-types.js';
import type { FrozenReading } from '../reading-navigation.js';
import type { SourceDto } from '../resource-types.js';
import type { ServiceArgs } from '../service-types.js';
import type { WorkspaceServices } from '../workspace-services.js';
import type { AdapterCaps } from '../config.js';
import { DocumentError } from '../errors.js';
import { fixedSelection } from './worksheet-reference.js';
import { parseResourceUri } from '../resource-uri.js';
import { isMultiple, type ViewPlan, type WindowRequest } from './plan.js';
import { documentResources, type ViewResources } from './resources.js';

export type ReadingView =
  | { kind: 'body'; plan: ViewPlan; reading: WindowCandidate }
  | { kind: 'navigation'; plan: ViewPlan; reading: FrozenReading }
  | { kind: 'sequence'; plan: ViewPlan; resources: ViewResources };

export interface BoundView {
  view: ReadingView;
  source: SourceDto;
  sourceHash?: string;
}

type DocumentInput = ServiceArgs & { workspace: string };

// One contiguous document slice and one sparse navigation index have compact encodings.
// For all other shapes, keep the resource binding alive until the window has consumed its inputs.
export async function withDocumentView<T>(service: WorkspaceServices, input: DocumentInput, caps: AdapterCaps,
  plan: ViewPlan, request: WindowRequest, work: (binding: BoundView) => Promise<T>): Promise<T> {
  const { selector, operation, before, after, field } = plan;
  function bind(view: ReadingView, address: Pick<BoundView, 'source' | 'sourceHash'>) {
    if (address.source.displayPath !== input.source.path) {
      throw new DocumentError('DOCUMENT_WORKER_PROTOCOL', 'Document reader source path did not match the authorized provider path');
    }
    return work({ view, source: address.source, sourceHash: address.sourceHash });
  }
  const sheetScope = selector.kind === 'sheets' && input.resourceUri && parseResourceUri(input.resourceUri).nodeLevel !== 'A';
  const target = {
    ...input, recalculate: plan.recalculate, content: plan.content,
    page: selector.kind === 'pages' ? selector.single : undefined,
    selection: selector.kind === 'sheets' && selector.selections.length === 1 && !sheetScope
      ? fixedSelection(selector.selections[0]!) : undefined,
    limit: request.limit, offset: plan.lines[0]!.start,
  };
  if (caps.pdfFirstPageThreshold && request.defaultReading && input.format === 'pdf' && !input.resourceUri
    && operation.kind === 'text' && selector.kind === 'resource' && !request.resume && (!plan.content || plan.content === 'visible')) {
    return service.withReading(target, async access => {
      const total = await access.pdfPageCount?.();
      if (total && total >= caps.pdfFirstPageThreshold && total <= caps.maxDocumentPages) {
        const paged: ViewPlan = { ...plan, selector: { kind: 'pages', intervals: [{ start: 1, end: Infinity }] } };
        return bind({ kind: 'sequence', plan: paged, resources: documentResources(access, paged, input.resourceUri, caps) }, access);
      }
      if (request.preferSequence) {
        return bind({ kind: 'sequence', plan, resources: documentResources(access, plan, input.resourceUri, caps) }, access);
      }
      const reading = await access.read({}, 1, caps.readLimit);
      return bind({ kind: 'body', plan, reading }, reading);
    });
  }
  const contiguousTail = plan.lines.length === 1 && plan.lines[0]!.end === Infinity;
  const literalNeedsProjection = operation.kind === 'literal' && (operation.raw || !operation.ignoreCase);
  if (request.preferSequence || isMultiple(selector) || !contiguousTail || (selector.kind === 'sheets' && !target.selection)
    || operation.kind === 'regex' || literalNeedsProjection || plan.outline || before || after || field || request.resume) {
    return service.withReading(target, access => bind({
      kind: 'sequence', plan, resources: documentResources(access, plan, input.resourceUri, caps),
    }, access));
  }
  if (operation.kind === 'text') {
    const reading = await service.readResource(target);
    return bind({ kind: 'body', plan, reading }, reading);
  }
  const reading = await service.readNavigation(target);
  return bind({ kind: 'navigation', plan, reading }, reading);
}
