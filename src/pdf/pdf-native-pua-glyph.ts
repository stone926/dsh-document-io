import type { PdfDeclarationFont } from './pdf-native-declaration-source.js';
import type { PdfDeclarationPageBudget, PdfGlyphSource } from './pdf-native-declaration-reading.js';
import { pdfLockedFontTable, pdfLockedPuaCandidate, type PdfPuaCandidate, type PdfPuaGlyphHypotheses,
  type PdfSourcePua } from './pdf-native-pua-evidence.js';
import { simplePdfGlyph } from './pdf-native-simple-font.js';
import type { PdfiumCharacter } from './pdfium-engine.js';
import type { PdfiumDeclarationObjects, PdfiumPaint } from './pdfium-engine-objects.js';
import type { PdfiumFontEvidence } from './pdfium-engine-font.js';
import { isPuaCode } from '../font/symbol-maps.js';
import { cffGlyphAdmission, cffGlyphText } from './pdf-native-embedded-font.js';
import { glyphNameMapping } from '../font/font-glyph-names.js';

export class PdfPuaGlyphs {
  readonly positions = new Map<PdfiumCharacter, PdfSourcePua>();
  private readonly hypotheses = new WeakMap<PdfDeclarationFont, Map<string, PdfPuaGlyphHypotheses | null>>();
  private readonly fontDigests = new WeakMap<PdfiumPaint, string | undefined>();

  constructor(private readonly objects: PdfiumDeclarationObjects, private readonly budget: PdfDeclarationPageBudget) {}

  bind(object: PdfiumPaint, font: PdfDeclarationFont, character: PdfiumCharacter, sourceText: string, source: PdfGlyphSource): PdfSourcePua | undefined {
    const point = sourceText.codePointAt(0), { fontName, font: locked } = character;
    if (!font.baseFont || !fontName || !character.textObjectIndex || point === undefined
      || !isPuaCode(point) || sourceText !== String.fromCodePoint(point)) return;
    const digest = font.cidFont || font.type1 || font.cff ? this.embeddedFontSha256(object) : undefined;
    const key = JSON.stringify([source.sourceCode, sourceText, fontName, locked, digest]);
    this.budget.spend(key.length + sourceText.length);
    let byOperand = this.hypotheses.get(font);
    if (!byOperand) this.hypotheses.set(font, byOperand = new Map());
    let hypothesis = byOperand.get(key);
    if (hypothesis === undefined) {
      hypothesis = glyphHypotheses(font, source.sourceCode, point, fontName, locked, digest) ?? null;
      this.budget.spend(JSON.stringify(hypothesis).length);
      byOperand.set(key, hypothesis);
    }
    if (hypothesis === null) return;
    const proof: PdfSourcePua = { sourceText, ...hypothesis, source };
    const count = 'candidates' in proof ? proof.candidates.length + 1 : 1;
    this.budget.spend(JSON.stringify(source).length + count * Math.ceil(Math.log2(count)));
    this.positions.set(character, proof);
    return proof;
  }

  private embeddedFontSha256(object: PdfiumPaint) {
    if (!this.fontDigests.has(object)) this.fontDigests.set(object, this.objects.embeddedFontSha256(object));
    return this.fontDigests.get(object);
  }
}

function glyphHypotheses(font: PdfDeclarationFont, sourceCode: string, sourcePoint: number, baseFont: string, locked: PdfiumFontEvidence | undefined,
  embeddedDigest: string | undefined): PdfPuaGlyphHypotheses | undefined {
  const common = { sourceFont: font.baseFont!, baseFont };
  if (font.cff && sourceCode.length === 2) {
    const code = Number.parseInt(sourceCode, 16);
    const resolved = font.cff.resolveGlyph(code, embeddedDigest);
    if (resolved.kind === 'notdef') return { reason: 'embedded-font-notdef' };
    if (resolved.kind !== 'glyph') return { reason: 'unverified-embedded-font-glyph' };
    const glyph = resolved.evidence;
    const text = cffGlyphText(glyph.glyphName);
    if (!text) return { reason: 'unverified-embedded-font-glyph', glyphName: glyph.glyphName };
    return { candidates: [{ rule: 'source-glyph-name', text, admission: cffGlyphAdmission(glyph),
      glyphName: glyph.glyphName, evidence: { ...common, ...glyph, basis: 'glyph-name', embedded: true } }] };
  }
  const table = pdfLockedFontTable(locked);
  if (font.simpleEncoding && locked && table === font.simpleEncoding.table) {
    const glyph = simplePdfGlyph(font.simpleEncoding, sourceCode, locked.embedded);
    if (glyph && 'reason' in glyph) return { reason: glyph.reason };
    if (glyph && locked.embedded) return { reason: 'unverified-embedded-font-glyph' };
    if (glyph && 'name' in glyph) return { candidates: [{ rule: 'source-glyph-name', text: glyph.text,
      admission: 'normative-decoding',
      glyphName: glyph.name, evidence: { ...locked, basis: 'glyph-name' } }] };
    if (glyph && 'byte' in glyph) {
      const candidate = pdfLockedPuaCandidate(locked, table, glyph.byte, 'source-symbol-byte');
      if (candidate) return { candidates: [candidate] };
    }
  }
  if (font.cidFont) {
    const glyph = font.cidFont.glyphSource(sourceCode);
    const program = font.cidFont.program();
    if (!glyph || !program || program.sha256 !== embeddedDigest) {
      return { reason: 'unverified-embedded-font-glyph' };
    }
    if (!glyph.glyphId) return { reason: 'embedded-font-notdef' };
    const resolver = program.resolve;
    if (!resolver) {
      if (program.glyphCount !== undefined && glyph.glyphId < program.glyphCount
        && locked?.embedded && table && locked.embeddedFontSha256 === program.sha256) {
        return { candidates: [] };
      }
      return { reason: 'unverified-embedded-font-glyph' };
    }
    if (!resolver.hasGlyphId(glyph.glyphId)) return { reason: 'unverified-embedded-font-glyph' };
    const proof = { ...common, ...glyph, embedded: true as const, fontProgramId: font.cidFont.programId, embeddedFontSha256: program.sha256 };
    const nominal = resolver.candidatesByCode(sourcePoint);
    const nominalMatches = nominal.candidates.some(candidate => candidate.glyphId === glyph.glyphId);
    const { candidates: glyphCandidates, countOmittedAlternatives } = nominalMatches
      ? nominal : resolver.candidatesByGlyphId(glyph.glyphId);
    const candidates: PdfPuaCandidate[] = glyphCandidates.filter(candidate => candidate.glyphId === glyph.glyphId)
      .map(({ evidence, ...candidate }) => ({ ...candidate,
      evidence: { ...proof, basis: candidate.rule } }));
    if (locked?.embedded && table && locked.embeddedFontSha256 === program.sha256) {
      for (const [priority, byte] of resolver.symbolBytesByGlyphId(glyph.glyphId).entries()) {
        const candidate = pdfLockedPuaCandidate(locked, table, byte, 'source-symbol-byte', {
          ...glyph, fontProgramId: proof.fontProgramId,
        });
        if (candidate) candidates.push({ ...candidate, preference: [priority] });
      }
    }
    return { candidates, countOmittedAlternatives };
  }
  if (font.type1 && sourceCode.length === 2) {
    const program = font.type1.program();
    const glyph = program?.glyphs.get(Number.parseInt(sourceCode, 16));
    if (program && glyph && program.sha256 === embeddedDigest) {
      return { candidates: [{ rule: 'source-glyph-name', text: glyph.text, glyphName: glyph.name,
        admission: glyphNameMapping(glyph.name)?.kind === 'explicit-unicode' ? 'conventional-mapping' : undefined,
        evidence: { ...common, basis: 'glyph-name', embedded: true, programOffset: glyph.programOffset,
          fontProgramId: font.type1.programId, embeddedFontSha256: program.sha256 } }] };
    }
  }
}
