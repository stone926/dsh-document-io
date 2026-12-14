import { createRequire } from 'node:module';
import { createHash } from 'node:crypto';
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DOCTOR_DOC_TEXT, doctorBinaryDocument } from './doctor-binary-doc.js';
import { writeDoctorWorkbook } from './doctor-workbook.js';
import { DOCTOR_SLIDE_TEXT, writeDoctorPresentation } from './doctor-presentation.js';
import { XlsxReader } from './xlsx-reader.js';
import { PdfWorker } from './pdf-worker-client.js';
import { OfficeWorker } from './office-worker-client.js';
import { DEFAULTS } from './document-service.js';
import { packagePath } from './package-root.js';
import { windowsMetafileBackend } from './office-gdiplus.js';
import { DocumentError } from './errors.js';
import { requireSharp, SHARP_UNAVAILABLE } from './sharp-runtime.js';

type JsonRecord = Record<string, unknown>;
function isRecord(value: unknown): value is JsonRecord {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}
function failure(error: unknown): JsonRecord {
  const code = isRecord(error) ? error.code : undefined;
  return { ok: false, code: typeof code === 'string' && /^(DOCUMENT_|FS_)/.test(code) ? code : 'DOCUMENT_DIAGNOSTIC_FAILED',
    ...(error instanceof DocumentError && error.reason === SHARP_UNAVAILABLE && { reason: error.reason, message: error.message, retryable: error.retryable }) };
}
async function diagnostic(action: () => Promise<unknown>): Promise<unknown> {
  try { return await action(); }
  catch (error) { process.exitCode = 1; return failure(error); }
}

export async function runDoctor(): Promise<void> {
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
  const nativePdf = new PdfWorker(DEFAULTS, root);
  const nativeWorkbook = new XlsxReader(DEFAULTS);
  const nativeOffice = new OfficeWorker(DEFAULTS, root);
  try {
    const pdfText = await diagnostic(() => nativePdf.request('health', { format: 'pdf', backend: 'pdf-text' }, { timeoutMs: 30000 }));
    const pdfRender = await diagnostic(() => nativePdf.request('health', { format: 'pdf', backend: 'rasterize' }, { timeoutMs: 30000 }));
    const workbook = await diagnostic(() => nativeWorkbook.request('health'));
    const structured = await diagnostic(() => nativeOffice.request('health', { format: 'pptx' }, { timeoutMs: 30000 }));
    const legacyDoc = await diagnostic(() => nativeOffice.request('health', { format: 'doc' }));
    const selftest: JsonRecord = {};
    selftest.generatedBinaryDoc = await diagnostic(async () => {
      const source = join(root, 'doctor.doc'), outputDir = join(root, 'binary-doc');
      await writeFile(source, doctorBinaryDocument());
      const result = await nativeOffice.request('word_binary', { source, outputDir, format: 'doc' }, { timeoutMs: 30000 });
      if (!result.artifacts?.manifest) throw new Error('Binary DOC diagnostic manifest missing');
      const graph = JSON.parse(await readFile(join(outputDir, 'word-graph.json'), 'utf8'));
      if (!graph.objects.some((object: {kind?: string; attributes?: JsonRecord}) => object.kind === 'text' && object.attributes?.text === DOCTOR_DOC_TEXT)) {
        throw new Error('Binary DOC diagnostic text mismatch');
      }
      return { passed: true };
    });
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
    selftest.generatedPresentation = await diagnostic(async () => {
      const source = join(root, 'doctor.pptx');
      const outputDir = join(root, 'presentation');
      await writeDoctorPresentation(source);
      const result = await nativeOffice.request('parse', { format: 'pptx', source, outputDir }, { timeoutMs: 30000 });
      const reading = await readFile(join(outputDir, 'view.txt'), 'utf8');
      if (result.pageCount !== 1 || !reading.split(/\r?\n/).includes(DOCTOR_SLIDE_TEXT)) throw new Error('Presentation text diagnostic failed');
      return { passed: true, pageCount: result.pageCount };
    });
    const doctorWmf = Buffer.from('010009000003280000000100070000000000050000000b0200000000050000000c0296002c0107000000fc020000ff0000000000040000002d010000070000001b047800f0001e003c00030000000000', 'hex');
    const doctorWmfSha = createHash('sha256').update(doctorWmf).digest('hex');
    const supportsMetafiles = process.platform === 'win32' && (process.arch === 'x64' || process.arch === 'arm64');
    if (supportsMetafiles && !windowsMetafileBackend) {
      process.exitCode = 1;
      selftest.generatedWindowsMetafile = { ok: false, code: 'DOCUMENT_BACKEND_UNAVAILABLE',
        dependency: `@koromix/koffi-win32-${process.arch}`, message: 'Reinstall the plugin with optional dependencies enabled.' };
    } else if (supportsMetafiles) {
      selftest.generatedWindowsMetafile = await diagnostic(async () => {
        const source = join(root, 'doctor.wmf'), outputDir = join(root, 'metafile');
        const imagePlan = { bytes: doctorWmf.length, sha256: doctorWmfSha, width: 64, height: 32 };
        await writeFile(source, doctorWmf);
        const result = await nativeOffice.request('render_static_image', { format: 'docx', source, outputDir, imagePlan,
          config: { maxImagePixels: 64 * 32 } }, { timeoutMs: 30000 });
        if (result.artifacts?.image !== 'image.png' || result.width !== imagePlan.width || result.height !== imagePlan.height) {
          throw new Error('Windows metafile diagnostic dimensions failed');
        }
        const sharp = requireSharp({ stage: 'doctor' });
        const pixels = await sharp(await readFile(join(outputDir, result.artifacts.image))).ensureAlpha()
          .extract({ left: 32, top: 16, width: 1, height: 1 }).raw().toBuffer();
        if (!pixels.equals(Buffer.from([255, 0, 0, 255]))) throw new Error('Windows metafile diagnostic pixels failed');
        return { passed: true, width: result.width, height: result.height };
      });
    }
    selftest.generatedMetafileSvg = await diagnostic(async () => {
      const source = join(root, 'doctor-svg.wmf'), outputDir = join(root, 'metafile-svg');
      const imagePlan = { bytes: doctorWmf.length, sha256: doctorWmfSha, width: 64, height: 32, backend: 'metafile-svg' as const };
      await writeFile(source, doctorWmf);
      const result = await nativeOffice.request('render_static_image', { format: 'docx', source, outputDir, imagePlan,
        config: { maxImagePixels: 64 * 32 } }, { timeoutMs: 30000 });
      if (result.artifacts?.image !== 'image.png' || result.width !== imagePlan.width || result.height !== imagePlan.height) {
        throw new Error('Cross-platform metafile SVG diagnostic dimensions failed');
      }
      const sharp = requireSharp({ stage: 'doctor' });
      const raw = await sharp(await readFile(join(outputDir, result.artifacts.image))).ensureAlpha().raw().toBuffer();
      const center = (16 * 64 + 32) * 4;
      if (!raw.subarray(center, center + 4).equals(Buffer.from([255, 0, 0, 255])) || raw[3] !== 0) {
        throw new Error('Cross-platform metafile SVG diagnostic pixels failed');
      }
      return { passed: true, width: result.width, height: result.height };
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
      runtimeRole: 'standalone-cli',
      hostPeers, hostReady, pdfText, pdfRender, structured, legacyDoc, workbook, office, selftest,
      temporaryDirectoryWritable: true, cache: { isolatedPerHost: true, maxBytes: 2147483648 },
    }, null, 2)}\n`);
    if (!hostReady) process.exitCode = 1;
  } finally {
    await nativeWorkbook.dispose();
    await nativePdf.dispose();
    await nativeOffice.dispose();
    await rm(root, { recursive: true, force: true });
  }
}
