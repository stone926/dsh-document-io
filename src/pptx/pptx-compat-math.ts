import { OmmlSourceError, renderOmml } from '../office/office-math-omml.js';
import type { OmmlConversion, OmmlRunContext } from '../office/office-math-omml.js';
import { DRAWING_FONT_FACES } from './pptx-fonts.js';
import { drawingFontEvidence } from './pptx-text-styles.js';
import type { DrawingTextStyles } from './pptx-text-styles.js';
import { A, M, child, children, descendants, isNamespace, isXml } from './pptx-xml.js';
import { isPua, isPuaCode, symbolMarker } from '../font/symbol-maps.js';
import type { XmlNode } from '../word/word-xml.js';

const DRAWING_APPEARANCE = new Set(['ln', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'effectLst',
  'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst']);
const DRAWING_FONTS = new Set(['latin', 'ea', 'cs', 'sym']);

function isDrawingRunProperties(node: XmlNode | undefined): boolean {
  return isXml(node, A, 'rPr') && (isXml(node.parent, M, 'r') || isXml(node.parent, M, 'ctrlPr'));
}

function isDrawingAppearance(node: XmlNode): boolean {
  if (!isNamespace(node.ns, A) || !node.parent) return false;
  return isDrawingRunProperties(node.parent) ? DRAWING_APPEARANCE.has(node.local) : !DRAWING_FONTS.has(node.parent.local);
}

function drawingMathContext(paragraph: XmlNode | undefined, styles: DrawingTextStyles): OmmlRunContext {
  const cached = new WeakMap<XmlNode, ReturnType<DrawingTextStyles['fonts']>>();
  return {
    isRunProperties: isDrawingRunProperties,
    isAppearance: isDrawingAppearance,
    resolveFont(run, code) {
      let fonts = cached.get(run);
      if (!fonts) {
        const [properties, extra] = children(run, A, 'rPr');
        if (extra) return { status: 'unknown', reason: 'duplicate-run-properties' };
        fonts = styles.fonts(paragraph, properties);
        cached.set(run, fonts);
      }
      const font = isPuaCode(code) ? fonts.symbol ?? fonts.latin : fonts.latin;
      if (!font) return undefined;
      return { ...drawingFontEvidence(font), ...(font.typeface ? { status: 'resolved', name: font.typeface, fontFace: fonts.face }
        : { status: 'unknown', reason: 'font-declaration-unresolved' }) };
    },
    decodeFont(font, code) {
      const face = DRAWING_FONT_FACES.find(candidate => candidate === font.fontFace);
      return styles.decodeFont(font.status === 'resolved' && typeof font.name === 'string' ? font.name : undefined, face, code);
    },
  };
}

export function renderPptxMath(math: XmlNode, styles: DrawingTextStyles): OmmlConversion | undefined {
  const source = child(math, M, 'oMath') ?? child(math, M, 'oMathPara');
  if (!source) return undefined;
  const paragraph = isXml(math.parent, A, 'p') ? math.parent : undefined;
  return renderPptxOmml(source, styles, paragraph);
}

export function renderPptxOmml(source: XmlNode, styles: DrawingTextStyles, paragraph?: XmlNode): OmmlConversion | undefined {
  try {
    return renderOmml(source, drawingMathContext(paragraph, styles));
  } catch (error) {
    if (!(error instanceof RangeError || error instanceof OmmlSourceError)) throw error;
    return undefined;
  }
}

export function pptxMathLatex(converted: OmmlConversion | undefined): string | undefined {
  return converted?.text.replace(/^(?:\\ |\s)+|(?:\\ |\s)+$/g, '') || undefined;
}

export function pptxMathFallbackText(math: XmlNode): string {
  const text = [...descendants(math, M, 't')].map(node => node.text).join('');
  return Array.from(text, scalar => isPua(scalar) ? symbolMarker(scalar.codePointAt(0)!) : scalar).join('');
}
