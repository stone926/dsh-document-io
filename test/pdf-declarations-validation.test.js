import assert from 'node:assert/strict';
import test from 'node:test';
import { validatePdfDeclarationCoverage, validatePdfDeclarations } from '../dist/pdf/pdf-declaration-validation.js';

const source = { pageId: '3 0 R', type: 'marked-content',
  location: { streamId: '7 0 R', invocation: 'page', offset: 14 }, objectPaths: [[1]], showRange: [0, 1] };
const actual = (text, nativeRange, logicalRange) => ({ kind: 'ActualText', source, text, nativeRange, logicalRange });

test('coverage diagnostics disclose and count unbound declarations on the same page', () => {
  const issues = { unboundActualText: 1, unboundTextShows: 0 };
  const alert = { code: 'PDF_DECLARATION_COVERAGE', severity: 'info' };
  validatePdfDeclarationCoverage(undefined, []);
  validatePdfDeclarationCoverage(issues, [alert]);
  validatePdfDeclarationCoverage({ ...issues, unboundActualText: 0, structureInspectionUnavailable: true }, [alert]);
  for (const [invalid, alerts] of [[undefined, [alert]], [issues, []], [issues, [alert, alert]],
    [{ ...issues, unboundTextShows: -1 }, [alert]], [{ ...issues, unboundActualText: 0 }, [alert]]]) {
    assert.throws(() => validatePdfDeclarationCoverage(invalid, alerts), { code: 'DOCUMENT_WORKER_PROTOCOL' });
  }
});

test('logical declaration ranges retain insertions, deletions, supplementary letters and line breaks', () => {
  const declarations = [actual('𝑥\r\nfi', [1, 2], [1, 7]), actual('', [3, 4], [8, 8])];
  assert.deepEqual([...validatePdfDeclarations('A𝑥\r\nfiB', 'AXBY', declarations)], [[1, [0, 1]], [2, [0, 2]]]);
  assert.deepEqual([...validatePdfDeclarations('α', '', [actual('α', [0, 0], [0, 1])])], [[1, [0, 1]]]);
});

test('logical evidence rejects unclaimed edits, reversed ranges and split supplementary characters', () => {
  for (const [text, native, declarations] of [
    ['Aft', 'Xfi', [actual('A', [0, 1], [0, 1])]],
    ['𝑥', 'x', [actual('\ud835', [0, 1], [0, 1]), actual('\udc65', [1, 1], [1, 2])]],
    ['axb', 'aYb', [actual('x', [2, 1], [1, 2])]],
    ['axb', 'aYb', [{ ...actual('x', [1, 2], [1, 2]), source: {} }]],
  ]) assert.throws(() => validatePdfDeclarations(text, native, declarations), { code: 'DOCUMENT_WORKER_PROTOCOL' });
});
