import { loadPdfDeclarationLibrary } from './pdf-native-declaration-package.js';

const library = loadPdfDeclarationLibrary();
export const decodePDFRawStream: typeof import('@cantoo/pdf-lib').decodePDFRawStream = library.decodePDFRawStream;
export const { PDFArray, PDFDict, PDFHexString, PDFName, PDFNull, PDFNumber, PDFObjectStreamParser,
  PDFParser, PDFRawStream, PDFRef, PDFString, pdfDocEncodingDecode } = library;

export type PDFArray = typeof PDFArray.prototype;
export type PDFDict = typeof PDFDict.prototype;
export type PDFName = typeof PDFName.prototype;
export type PDFRawStream = typeof PDFRawStream.prototype;
export type PDFRef = typeof PDFRef.prototype;
export type { PDFContext, PDFObject } from '@cantoo/pdf-lib';
