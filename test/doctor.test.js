import assert from 'node:assert/strict';
import test from 'node:test';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { fileURLToPath } from 'node:url';

const cli = fileURLToPath(new URL('../dist/cli.js', import.meta.url));
const run = promisify(execFile);

test('doctor exercises binary Word, native presentations, spreadsheets and PDF with just Node on PATH', async () => {
  const { dirname } = await import('node:path');
  const { stdout } = await run(process.execPath, [cli, 'doctor'], { env: { ...process.env, PATH: dirname(process.execPath) } });
  const report = JSON.parse(stdout);
  assert.equal(report.hostReady, true);
  assert.equal(report.legacyDoc.backend, 'node-office');
  for (const name of ['generatedBinaryDoc', 'generatedPresentation', 'savedFormulaAndCache', 'generatedPdfText', 'generatedPdfRender']) {
    assert.equal(report.selftest[name].passed, true, JSON.stringify(report.selftest[name]));
  }
});
