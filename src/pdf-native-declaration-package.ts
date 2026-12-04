import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

export const PDF_DECLARATION_PACKAGE = '@cantoo/pdf-lib';
export const pdfDeclarationPackageEntry = () => new URL(import.meta.resolve(PDF_DECLARATION_PACKAGE));
export const pdfDeclarationDistribution = () => new URL('../dist/pdf-lib.min.js', pdfDeclarationPackageEntry());

const require = createRequire(import.meta.url);

export function loadPdfDeclarationLibrary(): typeof import('@cantoo/pdf-lib') {
  return require(fileURLToPath(pdfDeclarationDistribution()));
}
