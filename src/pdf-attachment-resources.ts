import type { DocumentResources } from './document-resources.js';
import { readArtifact } from './cache.js';
import { aborted } from './errors.js';
import { hash } from './resource-registry.js';
import { resourceUri } from './resource-uri.js';
import { EMBEDDED_OFFICE_MANIFEST, loadEmbeddedOfficeArtifacts } from './embedded-office-artifacts.js';
import { prepareEmbeddedOfficeReferences } from './embedded-office-resources.js';
import { pdfJob } from './pdf-job.js';
import { attachmentText, textAttachmentFile, textAttachmentName, type PdfTextAttachment } from './pdf-native-text-attachment.js';
import type { PdfAttachment, PdfStructure } from './pdf-structure.js';
import { alert, fail, ref } from './resource-projection-utils.js';
import type { BoundResource, ResourceReference, ResourceState } from './resource-types.js';

const INDEX = 'embedded-documents/index.txt';
const DATA = 'embedded-documents/data.json';

export function pdfAttachmentRoute(route: string) {
  return route === INDEX || route === DATA || /^embedded-documents\/[1-9]\d*\/reading\.txt$/u.test(route);
}

async function loadTexts(owner: DocumentResources, state: ResourceState, version: number | undefined, attachments: PdfAttachment[],
  directory: string, artifacts: Record<string, Buffer>, signal: AbortSignal) {
  const { registry, config } = owner;
  const texts = new Map<number, PdfTextAttachment & { artifact: string; route: string; uri: string; format: string }>();
  let remaining = Math.min(config.maxPdfAttachmentTextBytes, config.maxArtifactBytes -
    Object.values(artifacts).reduce((n, file) => n + file.length, 0));
  const { textFiles } = JSON.parse(artifacts[EMBEDDED_OFFICE_MANIFEST]!.toString('utf8')) as { textFiles: PdfTextAttachment[] };
  if (!Array.isArray(textFiles) || textFiles.length > attachments.length) fail('WORKER_PROTOCOL', 'Invalid PDF text attachment manifest.');
  for (const file of textFiles) {
    aborted(signal);
    const name = attachments[file?.ordinal - 1]?.name;
    if (!name || !textAttachmentName(name) || !Number.isSafeInteger(file.ordinal) || texts.has(file.ordinal) ||
      !Number.isSafeInteger(file.bytes) || file.bytes <= 0 || file.bytes > remaining || file.bytes > config.maxInputBytes ||
      typeof file.sha256 !== 'string' || !/^[\da-f]{64}$/u.test(file.sha256)) {
      fail('WORKER_PROTOCOL', 'Invalid PDF text attachment reference.');
    }
    const data = await readArtifact(directory, textAttachmentFile(file), file.bytes);
    const text = attachmentText(name, data);
    if (!text || data.length !== file.bytes || hash(data) !== file.sha256) fail('WORKER_PROTOCOL', 'Invalid PDF text attachment data.');
    remaining -= file.bytes;
    if (Buffer.byteLength(text) > config.maxViewBytes) continue;
    const route = 'embedded-documents/' + file.ordinal + '/reading.txt';
    const artifact = await registry.putBytes(state, Buffer.from(text), 'txt');
    texts.set(file.ordinal, { ...file, artifact, route, uri: resourceUri(registry.addressName(state.mount), route, version),
      format: name.slice(name.lastIndexOf('.') + 1).toLowerCase() });
  }
  return texts;
}

export async function ensurePdfAttachments(owner: DocumentResources, bound: BoundResource) {
  const { registry, config, service } = owner;
  const { mount } = bound.state;
  return owner.flights.run(mount + ':pdf-attachments', async signal => {
    const state = await registry.load(mount, signal);
    if (state.resources[INDEX]) return state;
    const atDepthLimit = (state.source.embedding?.depth ?? 0) >= config.maxEmbeddedDepth;
    const structure: PdfStructure | undefined = state.pdf?.structure
      ? JSON.parse((await registry.bytes(state, state.pdf.structure)).toString('utf8')) : undefined;
    if (!structure?.attachments?.length) fail('RESOURCE_NOT_FOUND', 'This PDF has no registered file attachments.');
    const attachments = structure.attachments;
    const parsed = atDepthLimit ? undefined : await pdfJob(service, { ...bound, state }, 'pdf_attachments', {}, config.parseTimeoutMs,
      async (result, directory) => {
        if (!result.artifacts?.embeddedDocuments) fail('WORKER_PROTOCOL', 'Missing PDF attachment inventory.');
        const artifacts = await loadEmbeddedOfficeArtifacts(directory, result.artifacts.embeddedDocuments, config.maxArtifactBytes,
          result.pageCount!, undefined, signal, config.maxInputBytes, config.maxArchiveEntries);
        const texts = await loadTexts(owner, state, bound.version, attachments, directory, artifacts, signal);
        return { metadata: result, artifacts, texts };
      }, signal);
    const embedded = parsed ? await prepareEmbeddedOfficeReferences(owner, { ...bound, state }, parsed, signal) : [];
    const byId = new Map(embedded.map(item => [item.sourceId, item]));
    const references: ResourceReference[] = [];
    const records = attachments.map((file, i) => {
      const item = byId.get('pdf-attachment-' + (i + 1)) ?? parsed?.texts.get(i + 1);
      return { ...file, format: item?.format, sha256: item?.sha256, bytes: item?.bytes, uri: item?.uri };
    });
    const lines = records.map(({ name, page, uri }, i) => {
      const location = page ? 'Page ' + page : 'Document';
      if (uri) references.push(ref(uri, name, 'text', i + 1));
      return location + ' attachment ' + (i + 1) + ' ' + JSON.stringify(name) + ' — '
        + (uri ?? (atDepthLimit ? '[embedded depth limit]' : '[unsupported or over budget]'));
    });
    const artifact = await registry.putBytes(state, Buffer.from(JSON.stringify(records)), 'json');
    const alerts = structure.incomplete ? [alert('PDF_STRUCTURE_INCOMPLETE', 'The PDF attachment inventory may be partial.')] : [];
    return registry.locked(mount, current => {
      if (current.resources[INDEX]) return current;
      const common = { type: 'text' as const, selection: 'PDF attachments', processedUnits: 1, totalUnits: 1, alerts };
      for (const file of parsed?.texts.values() ?? []) {
        registry.publish(current, file.route, { ...common, lines: [], references: [], artifactText: file.artifact,
          selection: 'PDF text attachment ' + file.ordinal, representation: 'pdf-attachment-text-v1' });
      }
      registry.publish(current, INDEX, { ...common, lines, references, representation: 'embedded-office-index-v1' });
      registry.publish(current, DATA, { ...common, lines: [], references: [], artifactText: artifact, representation: 'pdf-attachments-v1' });
      return current;
    }, signal);
  }, bound.args.signal);
}
