import { mkdir, readFile, stat, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { DocumentError } from './errors.js';
import { legacyOfficeOperation } from './legacy-office.js';
import { ownedPath, serveWorker, type WorkerFrame } from './node-worker-server.js';
import { packOfficeResult } from './office-result.js';
import { officeParseFingerprint } from './office-parse-identity.js';
import type { DocumentConfig, Selection } from './service-types.js';
import type { WorkerRequestData } from './worker-types.js';

interface Request extends WorkerFrame {
  format: string; config: DocumentConfig; source: string; outputDir?: string; page?: number; pageLimit?: boolean;
  parserFingerprint?: string; selection?: Selection; slidePages?: readonly number[];
  imagePlan?: WorkerRequestData['imagePlan']; failure?: WorkerRequestData['failure'];
}

let imagesConfigured = false;
async function configureImages(): Promise<void> {
  if (imagesConfigured) return;
  const { default: sharp } = await import('sharp');
  sharp.cache(false);
  imagesConfigured = true;
}

await serveWorker('Office', async (task: Request, root) => {
  const { format, config, op, page, slidePages } = task;
  const source = await ownedPath(root, task.source, false);
  const input = await stat(source);
  if (!input.isFile()) throw new DocumentError('DOCUMENT_CORRUPT', 'Office snapshot is unavailable.');
  if (input.size > config.maxInputBytes) throw new DocumentError('DOCUMENT_TOO_LARGE', 'Office input exceeds the byte limit.', { stage: 'inspect' });
  const output = task.outputDir ? await ownedPath(root, task.outputDir, true) : undefined;
  if (output === source) throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Office artifacts require a separate directory.');
  if ((format === 'doc' || format === 'xls' || format === 'ppt') && (op === 'inspect' || op === 'prepare_legacy' || op === 'prepare_slide_pdf')) {
    return packOfficeResult(await legacyOfficeOperation(op, source, format, output, config, task.pageLimit !== false, task.selection), source);
  }
  if (format === 'doc' && output && (op === 'word_binary' || op === 'word_legacy' || op === 'word_prepare_doc')) {
    if (op === 'word_binary') await configureImages();
    const { docBinaryOperation } = await import('./doc-binary-operations.js');
    return packOfficeResult(await docBinaryOperation(op, source, output, config, task.failure), source);
  }
  if (op === 'render_static_image' && format === 'docx' && output) {
    const plan = task.imagePlan;
    if (!plan || ![plan.bytes, plan.width, plan.height].every(value => Number.isSafeInteger(value) && value > 0) || !/^[a-f0-9]{64}$/.test(plan.sha256)) {
      throw new DocumentError('DOCUMENT_PROTOCOL_ERROR', 'Invalid Office static image plan.', { stage: 'ipc' });
    }
    if (input.size !== plan.bytes) throw new DocumentError('DOCUMENT_RESOURCE_REPRODUCTION_MISMATCH', 'The saved image byte count differs from its source plan.', { stage: 'render' });
    await configureImages();
    const { rasterWordPreview } = await import('./word-preview.js');
    const png = await rasterWordPreview(await readFile(source), { ...config, ...plan, backend: 'windows-gdiplus' });
    const image = 'image.png';
    await mkdir(output, { recursive: true, mode: 0o700 });
    await writeFile(join(output, image), png, { flag: 'wx', mode: 0o600 });
    return { artifacts: { image }, width: plan.width, height: plan.height };
  }
  if (format !== 'pptx' || op !== 'parse' || !output) throw new DocumentError('DOCUMENT_PROTOCOL_ERROR', 'Unsupported native Office worker operation.', { stage: 'ipc' });
  if (page !== undefined && slidePages !== undefined) throw new DocumentError('DOCUMENT_INVALID_ARGUMENT', 'Select a slide or a set of slides.', { stage: 'ipc' });
  const fingerprint = await officeParseFingerprint(config);
  if (task.parserFingerprint && fingerprint !== task.parserFingerprint) throw new DocumentError('DOCUMENT_BACKEND_CHANGED', 'Presentation parser changed before reading.', { retryable: true });
  await configureImages();
  const { parsePresentation } = await import('./pptx-parser.js');
  const result = await parsePresentation(source, output, config, fingerprint,
    slidePages ? { pages: slidePages } : page === undefined ? undefined : { start: page, end: page });
  return packOfficeResult(result, source);
});
