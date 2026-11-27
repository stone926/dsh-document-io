import test from 'node:test';
import assert from 'node:assert/strict';
import { runDoctor } from '../dist/doctor.js';
import { WorkerSupervisor } from '../dist/worker-supervisor.js';
import { PdfWorker } from '../dist/pdf-worker-client.js';
import { OfficeWorker } from '../dist/office-worker-client.js';

function captureDoctor(t) {
  const outputs = [];
  const exitCode = process.exitCode;
  t.after(() => { process.exitCode = exitCode; });
  const originalWrite = process.stdout.write;
  t.mock.method(process.stdout, 'write', function (...args) {
    if (typeof args[0] === 'string' && args[0].startsWith('{')) { outputs.push(args[0]); return true; }
    return originalWrite.apply(this, args);
  });
  return () => JSON.parse(outputs.join(''));
}

test('original DOC backend failure preserves independent PDF and PPTX diagnostic evidence', async t => {
  const calls = [];
  const reportFrom = captureDoctor(t);
  const originalRequest = WorkerSupervisor.prototype.request;
  t.mock.method(WorkerSupervisor.prototype, 'request', async function (op, data, options) {
    if (this instanceof PdfWorker || this instanceof OfficeWorker) return originalRequest.call(this, op, data, options);
    calls.push({ op, data });
    throw Object.assign(new Error('original DOC parser unavailable'), { code: 'DOCUMENT_BACKEND_UNAVAILABLE' });
  });
  await runDoctor({
    binding: { pythonExecutable: '/nonexistent-docio-test/python', generation: 'test-generation', capabilities: { word: { ready: false } } },
  });
  const report = reportFrom();
  assert.match(report.pdfText.pdfTextFingerprint, /^[a-f0-9]{64}$/);
  assert.match(report.pdfRender.renderFingerprint, /^[a-f0-9]{64}$/);
  assert.equal(report.legacyDoc.code, 'DOCUMENT_BACKEND_UNAVAILABLE');
  assert.match(report.structured.parseFingerprint, /^[a-f0-9]{64}$/);
  assert.deepEqual(report.selftest.generatedPresentation, { passed: true, pageCount: 1 });
  if (process.platform === 'win32' && (process.arch === 'x64' || process.arch === 'arm64')) {
    assert.deepEqual(report.selftest.generatedWindowsMetafile, { passed: true, width: 64, height: 32 });
  }
  assert.deepEqual(report.selftest.generatedPdfText, { passed: true, pageCount: 1 });
  assert.deepEqual(report.selftest.generatedPdfRender, { passed: true, width: 200, height: 200 });
  assert.deepEqual(calls, [{ op: 'health', data: { format: 'doc' } }]);
});

test('a missing private Python binding leaves Node PDF and PPTX diagnostics available', async t => {
  const reportFrom = captureDoctor(t);
  const originalRequest = WorkerSupervisor.prototype.request;
  t.mock.method(WorkerSupervisor.prototype, 'request', async function (op, data, options) {
    assert.ok(this instanceof PdfWorker || this instanceof OfficeWorker, 'doctor must not run Python checks without a verified binding');
    return originalRequest.call(this, op, data, options);
  });
  const setupFailure = { code: 'SETUP_REQUIRED', message: 'Prepare the selected profile in the plugin details.' };
  await runDoctor({ setupFailure });
  const report = reportFrom();
  assert.match(report.pdfText.pdfTextFingerprint, /^[a-f0-9]{64}$/);
  assert.deepEqual(report.selftest.generatedPdfText, { passed: true, pageCount: 1 });
  assert.deepEqual(report.pythonEnvironment, { ok: false, ...setupFailure });
  assert.deepEqual(report.legacyDoc, report.pythonEnvironment);
  assert.match(report.structured.parseFingerprint, /^[a-f0-9]{64}$/);
  assert.deepEqual(report.selftest.generatedPresentation, { passed: true, pageCount: 1 });
  assert.match(report.pdfRender.renderFingerprint, /^[a-f0-9]{64}$/);
  assert.deepEqual(report.selftest.generatedPdfRender, { passed: true, width: 200, height: 200 });
  assert.deepEqual(report.office, {
    provider: 'dsh-office-kit',
    status: 'requires-target-host',
    message: 'Check Office conversion, recalculation and rendering inside the target DSH Host.',
    worksheetRangeImage: { enabledByDefault: true },
  });
  assert.equal(process.exitCode, 1);
});
