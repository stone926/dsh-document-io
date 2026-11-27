import { createRequire } from 'node:module';
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { writeDoctorWorkbook } from './doctor-workbook.js';
import { XlsxReader } from './xlsx-reader.js';
import { PdfWorker } from './pdf-worker-client.js';
import { DEFAULTS } from './document-service.js';
import { WorkerSupervisor } from './worker-supervisor.js';
import { packagePath } from './package-root.js';
import type { BoundEnvironment } from './setup-types.js';

type JsonRecord = Record<string, unknown>;
export type DoctorEnvironment = { binding: BoundEnvironment; setupFailure?: never } |
  { binding?: never; setupFailure: { code: string; message: string } };
function isRecord(value: unknown): value is JsonRecord {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}
function failure(error: unknown): JsonRecord {
  const code = isRecord(error) ? error.code : undefined;
  return { ok: false, code: typeof code === 'string' && /^(DOCUMENT_|FS_)/.test(code) ? code : 'DOCUMENT_DIAGNOSTIC_FAILED' };
}
async function diagnostic(action: () => Promise<unknown>): Promise<unknown> {
  try { return await action(); }
  catch (error) { process.exitCode = 1; return failure(error); }
}

export async function runDoctor(environment: DoctorEnvironment): Promise<void> {
  const require = createRequire(packagePath('package.json'));
  const manifestValue: unknown = JSON.parse(await readFile(packagePath('package.json'), 'utf8'));
  if (!isRecord(manifestValue) || typeof manifestValue.name !== 'string' || typeof manifestValue.version !== 'string' || !isRecord(manifestValue.peerDependencies)) throw new Error('Invalid package manifest');
  const manifest = manifestValue;
  const peers = manifest.peerDependencies as JsonRecord;
  const peerMeta = isRecord(manifest.peerDependenciesMeta) ? manifest.peerDependenciesMeta : {};
  const hostPeers: Record<string, { installed: string | null; optional: boolean }> = {};
  for (const name of Object.keys(peers)) {
    const metadata = peerMeta[name];
    const optional = isRecord(metadata) && metadata.optional === true;
    try {
      const peerManifest: unknown = JSON.parse(await readFile(require.resolve(`${name}/package.json`), 'utf8'));
      hostPeers[name] = { installed: isRecord(peerManifest) && typeof peerManifest.version === 'string' ? peerManifest.version : null, optional };
    } catch { hostPeers[name] = { installed: null, optional }; }
  }
  const root = await mkdtemp(join(tmpdir(), 'dsh-document-doctor-'));
  const binding = environment.binding;
  const worker = binding && new WorkerSupervisor({ root, pythonPath: binding.pythonExecutable });
  const pythonEnvironment = environment.setupFailure ? { ok: false, ...environment.setupFailure } : { ok: true };
  const nativePdf = new PdfWorker(DEFAULTS, root);
  const nativeWorkbook = new XlsxReader(DEFAULTS);
  try {
    const pythonCheck = (action: (worker: WorkerSupervisor) => Promise<unknown>) =>
      worker ? diagnostic(() => action(worker)) : pythonEnvironment;
    const pdfText = await diagnostic(() => nativePdf.request('health', { format: 'pdf', backend: 'pdf-text' }, { timeoutMs: 30000 }));
    const pdfRender = await diagnostic(() => nativePdf.request('health', { format: 'pdf', backend: 'rasterize' }, { timeoutMs: 30000 }));
    const workbook = await diagnostic(() => nativeWorkbook.request('health'));
    const structured = await pythonCheck(worker => worker.request('health', { format: 'pptx' }, { timeoutMs: 30000 }));
    const selftest: JsonRecord = {};
    selftest.savedFormulaAndCache = await diagnostic(async () => {
      await writeDoctorWorkbook(join(root, 'doctor.xlsx'));
      await nativeWorkbook.request('parse', {
        source: join(root, 'doctor.xlsx'), outputDir: join(root, 'workbook'), format: 'xlsx',
        selection: { sheet: 'Data 数据', range: 'A1:B3' },
      }, { timeoutMs: 30000 });
      const ir: unknown = JSON.parse(await readFile(join(root, 'workbook', 'workbook.json'), 'utf8'));
      if (!isRecord(ir) || !Array.isArray(ir.sheets)) throw new Error('Invalid workbook diagnostic');
      const cells = ir.sheets.flatMap(sheet => isRecord(sheet) && Array.isArray(sheet.cells) ? sheet.cells : []);
      const cell = cells.find(value => isRecord(value) && value.address === 'B3');
      const cached = isRecord(cell) && isRecord(cell.cached) ? cell.cached : undefined;
      if (!isRecord(cell) || cell.formula !== '=B2*2' || cached?.value !== '246' || cached.numericEncoding !== 'decimal-lexeme') throw new Error('Workbook cache diagnostic failed');
      return { passed: true, inspectedCells: cells.length, recalculated: false };
    });
    const expectedText = 'docio PDF text';
    const stream = `BT /F1 10 Tf 10 60 Td (${expectedText}) Tj ET\n`;
    const objects = [
      '<< /Type /Catalog /Pages 2 0 R >>',
      '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
      '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>',
      '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
      `<< /Length ${Buffer.byteLength(stream)} >>\nstream\n${stream}endstream`,
    ];
    let pdf = '%PDF-1.4\n';
    const offsets = [0];
    objects.forEach((body, index) => { offsets.push(Buffer.byteLength(pdf)); pdf += `${index + 1} 0 obj\n${body}\nendobj\n`; });
    const xref = Buffer.byteLength(pdf);
    pdf += `xref\n0 ${offsets.length}\n0000000000 65535 f \n${offsets.slice(1).map(offset => `${String(offset).padStart(10, '0')} 00000 n \n`).join('')}trailer\n<< /Size ${offsets.length} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
    const source = join(root, 'selftest.pdf');
    await writeFile(source, pdf);
    selftest.generatedPdfText = await diagnostic(async () => {
      const outputDir = join(root, 'pdf-text');
      const parsed = await nativePdf.request('pdf_text_document', { source, outputDir, format: 'pdf' }, { timeoutMs: 30000 });
      const reading = await readFile(join(outputDir, 'reading.txt'), 'utf8');
      if (parsed.pageCount !== 1 || !reading.split(/\r?\n/).includes(expectedText)) throw new Error('PDF text diagnostic failed');
      return { passed: true, pageCount: parsed.pageCount };
    });
    selftest.generatedPdfRender = await diagnostic(async () => {
      const outputDir = join(root, 'page');
      const inspected = await nativePdf.request('inspect', { source, format: 'pdf' }, { timeoutMs: 30000 });
      const page = await nativePdf.request('render_page', { source, outputDir, format: 'pdf', page: 1 }, { timeoutMs: 30000 });
      const png = await readFile(join(outputDir, 'page.png'));
      if (inspected.pageCount !== 1 || page.pageCount !== 1 || page.page !== 1 || png.length < 24 ||
          png.subarray(0, 8).toString('hex') !== '89504e470d0a1a0a' || png.readUInt32BE(16) !== page.width || png.readUInt32BE(20) !== page.height) {
        throw new Error('PDF rendering diagnostic failed');
      }
      return { passed: true, width: page.width, height: page.height };
    });
    const office = {
      provider: 'dsh-office-kit',
      status: 'requires-target-host',
      message: 'Check Office conversion, recalculation and rendering inside the target DSH Host.',
      worksheetRangeImage: { enabledByDefault: DEFAULTS.enableWorksheetRangeImages },
    };
    const hostReady = Object.values(hostPeers).every(peer => peer.optional || peer.installed !== null);
    process.stdout.write(`${JSON.stringify({
      plugin: `${manifest.name}@${manifest.version}`, node: process.version, os: process.platform, arch: process.arch,
      runtimeRole: 'standalone-cli', generation: binding?.generation ?? null,
      capabilities: binding?.capabilities ?? null, pythonEnvironment,
      hostPeers, hostReady, pdfText, pdfRender, structured, workbook, office, selftest,
      temporaryDirectoryWritable: true, cache: { isolatedPerHost: true, maxBytes: 2147483648 },
    }, null, 2)}\n`);
    if (!hostReady || !binding) process.exitCode = 1;
  } finally {
    await nativeWorkbook.dispose();
    await nativePdf.dispose();
    await worker?.dispose();
    await rm(root, { recursive: true, force: true });
  }
}
