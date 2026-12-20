import test from 'node:test';
import assert from 'node:assert/strict';
import { OfficeKitError } from '@deepseek-ai/dsh-office-kit';
import { DocumentError } from '../dist/errors.js';
import { officeImageFailure } from '../dist/office/office-image-recovery.js';
import { officeError } from '../dist/office/office-errors.js';

const known = [
  ['invalid-document', 'Legacy Office input has an invalid or truncated compound-file header.', 'cfb-header-or-sector-layout', /sector size/],
  ['invalid-document', 'Legacy Office input must contain an OLE compound document.', 'cfb-signature-missing', /OLE compound-file signature/],
  ['invalid-document', 'Input is not a supported, bounded OOXML archive.', 'ooxml-archive-invalid-or-out-of-bounds', /OOXML archive/],
  ['invalid-document', 'The document contains no renderable pages.', 'no-renderable-pages', /no pages/],
  ['invalid-document', 'The exact worksheet name does not exist or the workbook has no visible sheets.', 'worksheet-missing-or-not-visible', /worksheet/],
];

test('known pinned backend diagnostics get stable, safe details', () => {
  for (const [code, diagnostic, detail, text] of known) {
    const cause = Object.assign(new Error(diagnostic), { code });
    const mapped = officeError(cause, 'dsh-office-kit', 'export-pdf');
    assert.equal(mapped.code, 'DOCUMENT_INVALID_FORMAT');
    assert.equal(mapped.stage, 'export-pdf');
    assert.equal(mapped.backend, 'dsh-office-kit');
    assert.equal(mapped.reason, 'invalid-document');
    assert.equal(mapped.details.diagnostic, detail);
    assert.match(mapped.message, text);
    assert.equal(mapped.cause, cause);
    assert.equal(mapped.retryable, false);
    assert.ok(!mapped.message.includes(diagnostic));
  }
});

test('unknown backend diagnostic and private text are withheld', () => {
  const secret = 'C:\\private\\person.xlsx cell A1=confidential';
  const cause = Object.assign(new Error(secret), { code: 'invalid-document' });
  const mapped = officeError(cause, 'dsh-office-kit', 'normalize');
  assert.equal(mapped.reason, 'invalid-document');
  assert.equal(mapped.details.diagnostic, undefined);
  assert.match(mapped.message, /invalid or cannot be interpreted/);
  assert.ok(!mapped.message.includes(secret));
  assert.equal(mapped.cause, cause);
});

test('known format-specific diagnostics classify only the pinned extension set', () => {
  const docx = officeError(Object.assign(new Error('Input does not contain a docx document.'), { code: 'invalid-document' }), 'dsh-office-kit', 'convert');
  assert.equal(docx.details.diagnostic, 'ooxml-main-part-missing');
  assert.match(docx.message, /DOCX document parts/);
  const unknown = officeError(Object.assign(new Error('Input does not contain a secret document.'), { code: 'invalid-document' }), 'dsh-office-kit', 'convert');
  assert.equal(unknown.details.diagnostic, undefined);
  assert.ok(!unknown.message.includes('secret'));
});

test('published categories preserve retryability and use category-specific advice', () => {
  const cases = [
    ['busy', 'DOCUMENT_BUSY', true, /retry/i],
    ['timeout', 'DOCUMENT_TIMEOUT', true, /retry/i],
    ['source-changed', 'DOCUMENT_SOURCE_CHANGED', true, /stable file/],
    ['invalid-request', 'DOCUMENT_INVALID_ARGUMENT', false, /rejected the requested conversion or selection/],
    ['unavailable', 'DOCUMENT_BACKEND_UNAVAILABLE', false, /do not substitute system soffice/],
    ['failed', 'DOCUMENT_CONVERSION_FAILED', false, /without a classified reason; a retry succeeds only if the failure was transient/],
  ];
  for (const [reason, code, retryable, advice] of cases) {
    const mapped = officeError(Object.assign(new Error('private native detail'), { code: reason }), 'native', 'startup');
    assert.equal(mapped.code, code);
    assert.equal(mapped.reason, reason);
    assert.equal(mapped.retryable, retryable);
    assert.match(mapped.message, advice);
    assert.ok(!mapped.message.includes('private native detail'));
  }
});

test('missing fonts point to the shared Office service configuration', () => {
  const cause = new OfficeKitError('unavailable', 'No usable fonts were found. Install fonts or configure fontDirectories before converting documents.');
  const mapped = officeError(cause, 'dsh-office-kit', 'rasterize');
  assert.equal(mapped.details.diagnostic, 'office-fonts-unavailable');
  assert.match(mapped.message, /configure fontDirectories on its Office Kit service/);
});

test('file-system failures of the conversion directory are classified apart from backend failures', () => {
  const io = code => Object.assign(new Error(`${code}: private path C:/secret/input.docx`), { code, syscall: 'open', path: 'C:/secret/input.docx' });
  for (const code of ['EBUSY', 'EMFILE', 'EAGAIN']) {
    const mapped = officeError(io(code), 'native', 'convert');
    assert.deepEqual([mapped.code, mapped.reason, mapped.retryable, mapped.details.diagnostic],
      ['DOCUMENT_BUSY', 'busy', true, `io-${code.toLowerCase()}`]);
    assert.ok(!mapped.message.includes('secret'));
  }
  for (const code of ['ENOSPC', 'EACCES', 'EPERM']) {
    const mapped = officeError(io(code), 'native', 'convert');
    assert.deepEqual([mapped.code, mapped.reason, mapped.retryable], ['DOCUMENT_STORAGE_UNAVAILABLE', 'storage-unavailable', true]);
    assert.match(mapped.message, /free space and access/);
    assert.ok(!mapped.message.includes('secret'));
  }
  assert.equal(officeError(Object.assign(new Error('x'), { code: 'EBUSY' }), 'native', 'convert').code, 'DOCUMENT_CONVERSION_FAILED');
});

test('existing document errors and cancellations keep their established behavior', () => {
  const error = new DocumentError('DOCUMENT_INVALID_FORMAT', 'already mapped', { stage: 'parse' });
  assert.equal(officeError(error, 'ignored', 'ignored'), error);
  const signal = new AbortController(); signal.abort();
  assert.equal(officeError(new Error('private'), 'native', 'convert', signal.signal).code, 'FS_ABORTED');
});

test('pinned Writer store failure exposes only the allowlisted subcode', () => {
  const secret = 'file:///C:/private/user/token/output.docx';
  const cause = Object.assign(new Error(`LibreOffice native conversion failed: exception: SfxBaseModel::impl_store <${secret}> failed: 0x507(Error Area:Io Class:Access Code:7)`), { code: 'failed', exitCode: 7 });
  const wrapped = new OfficeKitError('failed', 'LibreOffice conversion failed.', { cause });
  const mapped = officeError(wrapped, 'dsh-office-kit', 'normalize');
  assert.equal(mapped.details.backendSubcode, '0x507');
  assert.equal(mapped.details.backendExitCode, 7);
  assert.equal(mapped.details.diagnostic, 'office-store-io-access-failed');
  assert.ok(!JSON.stringify(mapped).includes(secret));
  assert.ok(!mapped.message.includes(secret));
  const unknown = officeError(Object.assign(new Error(cause.message.replace('0x507', '0x508')), { code: 'failed' }), 'dsh-office-kit', 'normalize');
  assert.equal(unknown.details.backendSubcode, undefined);
});

test('only bounded numeric structured exit codes cross the Office error boundary', () => {
  for (const exitCode of [1, 3221225477]) {
    const mapped = officeError({ code: 'failed', exitCode, stderr: 'secret', subcode: 'secret', cause: { exitCode: 7 } }, 'dsh-office-kit', 'normalize');
    assert.equal(mapped.details.backendExitCode, exitCode);
    assert.ok(!JSON.stringify(mapped).includes('secret'));
  }
  for (const exitCode of ['7 C:/private', NaN, 1.5, Infinity, -2147483649, 4294967296]) {
    assert.equal(officeError({ code: 'failed', exitCode }, 'dsh-office-kit', 'normalize').details.backendExitCode, undefined);
  }
});

test('layout recovery is scoped to a public revision and preserves the original failure for other waiters', () => {
  const state = { format: 'ppt', alias: 'sample.ppt', mount: 'r_' + 'a'.repeat(24) };
  const bound = { state, version: 7 };
  const args = { modelRead: true, pages: { prefix: [1, 2], from: 5 } };
  const cause = new DocumentError('DOCUMENT_CORRUPT', 'incorrect CFB FAT metadata sector markers', {
    stage: 'inspect', backend: 'legacy-container', reason: 'legacy-container-padding-unproven',
  });
  assert.throws(() => officeImageFailure(cause, bound, args), error => {
    assert.notEqual(error, cause);
    assert.equal(error.cause, cause);
    assert.equal(error.code, cause.code);
    assert.equal(error.reason, cause.reason);
    assert.equal(error.stage, cause.stage);
    assert.match(error.message, /layout copy.*CFB FAT/);
    assert.deepEqual(error.details.recovery, { file_path: 'docio://sample.ppt/versions/7', pages: '1-2,5-' });
    return true;
  });
  assert.equal(cause.details.recovery, undefined);
  const pass = (error, context = bound, selection = args) =>
    assert.throws(() => officeImageFailure(error, context, selection), actual => actual === error);
  pass(cause, { ...bound, state: { ...state, alias: undefined } });
  pass(cause, bound, { ...args, modelRead: undefined });
  pass(cause, bound, { ...args, signal: AbortSignal.abort() });
  pass(new DocumentError('DOCUMENT_CORRUPT', 'Invalid data'));
  pass(new DocumentError('DOCUMENT_RENDER_FAILED', 'Already handled', { recovery: null }));
  pass(new DocumentError('DOCUMENT_SOURCE_CHANGED', 'Source changed'));
});
