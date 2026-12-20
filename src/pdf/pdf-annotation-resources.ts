import { readArtifact } from '../cache.js';
import type { DocumentResources } from '../document-resources.js';
import { alert, fail } from '../resource-projection-utils.js';
import type { BoundResource, ResourceState } from '../resource-types.js';
import { fieldGroup } from './pdf-annotation-reading.js';
import { pdfJob } from './pdf-job.js';
import { redactionPages, validPdfVisual, type PdfPageVisual, type PdfStructure } from './pdf-structure.js';
import { structureReading } from './pdf-structure-reading.js';

export function publishedPdfPages(state: ResourceState) {
  const selections = state.pdf?.selections;
  return selections?.all?.pages ?? Object.values(selections ?? {}).flatMap(value => value.pages);
}

// Publish the same root field view whether the mount was first opened at
// a single page, through a field query or as a full document.
export async function ensureDocumentAnnotations(owner: DocumentResources, bound: BoundResource, group: string) {
  const { registry, config, service } = owner;
  const route = group + '.txt', { mount } = bound.state;
  return owner.flights.run(mount + ':' + route, async signal => {
    const state = await registry.load(mount, signal);
    if (state.resources[route]) return state;
    const structure: PdfStructure | undefined = state.pdf?.structure
      ? JSON.parse((await registry.bytes(state, state.pdf.structure)).toString('utf8')) : undefined;
    const annotations = structure?.annotations;
    const wanted = new Set<number>();
    for (const item of annotations ?? []) {
      if (item.page && item.rect && fieldGroup(item) === group) wanted.add(item.page);
    }
    const numbers = [...wanted].sort((a, b) => a - b).slice(0, config.maxDocumentPages);
    const known = new Map(publishedPdfPages(state).map(entry => [entry.page, entry]));
    const entries: PdfPageVisual[] = [];
    const missing: number[] = [];
    for (const page of numbers) {
      const entry = known.get(page);
      if (entry) entries.push(entry);
      else missing.push(page);
    }
    if (missing.length) {
      const redacted = redactionPages(annotations);
      await pdfJob(service, { ...bound, state }, 'pdf_annotations', { pages: missing }, config.totalTimeoutMs,
        async (result, directory) => {
          const data = await readArtifact(directory, result.artifacts?.anchors, config.maxArtifactBytes);
          const extra = JSON.parse(data.toString('utf8')) as PdfPageVisual[];
          if (!Array.isArray(extra) || extra.length !== missing.length) fail('WORKER_PROTOCOL', 'Invalid PDF annotation index.');
          for (const [i, entry] of extra.entries()) {
            if (entry?.page !== missing[i] || entry.visual !== undefined &&
              !validPdfVisual(entry.visual, entry.page, annotations, redacted.has(entry.page))) {
              fail('WORKER_PROTOCOL', 'PDF annotation positions do not match their source page.');
            }
            entries.push(entry);
          }
        }, signal);
    }
    const reading = structureReading(route, structure, config, entries);
    if (wanted.size > numbers.length || entries.some(entry => !entry.visual)) {
      reading.alerts.push(alert('PDF_STRUCTURE_INCOMPLETE', 'Some PDF annotations have no page context. Read their pages for details.'));
    }
    return registry.locked(mount, current => {
      if (!current.resources[route]) registry.publish(current, route, reading);
      return current;
    }, signal);
  }, bound.args.signal);
}
