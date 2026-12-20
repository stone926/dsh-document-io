import { DocumentError } from '../errors.js';
import { readDrawingThemeColors, readDrawingThemeFonts } from '../font/font-theme.js';
import { pptxRelationshipKind, type PptxPackage } from './pptx-package.js';
import { PptxEmbeddedFonts } from './pptx-fonts.js';
import { DrawingTextStyles } from './pptx-text-styles.js';
import type { DrawingFontTheme, DrawingStylePart } from './pptx-text-styles.js';
import { A, P, child, children, isXml } from './pptx-xml.js';
import type { XlsxRelationship } from '../xlsx/xlsx-opc.js';

const SHARED_XML_BYTES = 2 * 1024 ** 2;
type Relationships = ReadonlyMap<string, XlsxRelationship>;
interface StylePart extends DrawingStylePart { bytes: number; relationships?: Relationships }

function formats(root?: DrawingStylePart['root'], inherited?: DrawingFontTheme) {
  const choices = children(root, A, 'fmtScheme');
  return choices.length ? choices.length === 1 ? choices[0] : undefined : inherited?.formats;
}

export class PptxStyleParts {
  private presentation?: Promise<{ defaults?: DrawingStylePart; embeddedFonts: PptxEmbeddedFonts }>;
  private sharedBytes = 0;
  private readonly shared = new Map<string, StylePart>();

  constructor(private readonly pkg: PptxPackage, private readonly unavailable: (page: number, kind: string, part: string) => void,
    private readonly normalized: boolean) {}

  private presentationStyles() {
    return this.presentation ??= this.pkg.presentationTextStyles().then(({ part, defaults, embeddedFonts }) =>
      ({ defaults, embeddedFonts: new PptxEmbeddedFonts(this.pkg, part, embeddedFonts) }));
  }

  async owned(part: string): Promise<DrawingTextStyles> {
    return new DrawingTextStyles(part, { normalized: this.normalized, embeddedFonts: (await this.presentationStyles()).embeddedFonts });
  }

  private async relationships(page: number, part: string): Promise<Relationships | undefined> {
    try { return await this.pkg.relations(part); }
    catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
      this.unavailable(page, 'style relationships for', part);
    }
  }

  private async linked(page: number, relationships: Relationships, kind: string, name: string, ns = P):
    Promise<StylePart | null | undefined> {
    const [relation, extra] = [...relationships.values()].filter(value => pptxRelationshipKind(value) === kind);
    if (!relation) return undefined;
    const part = this.pkg.target(relation);
    if (!part || extra) {
      this.unavailable(page, name, extra ? `${relation.target}, ${extra.target}` : relation.target);
      return null;
    }
    const cached = this.shared.get(part);
    if (cached) {
      if (!isXml(cached.root, ns, name)) {
        this.unavailable(page, name, part);
        return null;
      }
      this.shared.delete(part);
      this.shared.set(part, cached);
      return cached;
    }
    let root;
    try { root = await this.pkg.xml(part, name, ns); }
    catch (error) {
      if (!(error instanceof DocumentError) || error.code !== 'DOCUMENT_CORRUPT') throw error;
      this.unavailable(page, name, part);
      return null;
    }
    const bytes = this.pkg.archive.size(part) ?? SHARED_XML_BYTES;
    const entry = { root, part, bytes, relationships: ns === P ? await this.relationships(page, part) : undefined };
    if (bytes <= SHARED_XML_BYTES) {
      while (this.sharedBytes + bytes > SHARED_XML_BYTES) {
        const [oldest, value] = this.shared.entries().next().value!;
        this.shared.delete(oldest);
        this.sharedBytes -= value.bytes;
      }
      this.shared.set(part, entry);
      this.sharedBytes += bytes;
    }
    return entry;
  }

  private async theme(page: number, relationships: Relationships, inherited?: DrawingFontTheme): Promise<DrawingFontTheme | undefined> {
    const linked = await this.linked(page, relationships, 'theme', 'theme', A);
    const base = linked ? { part: linked.part, fonts: readDrawingThemeFonts(linked.root), colors: readDrawingThemeColors(linked.root),
      formats: formats(child(linked.root, A, 'themeElements')), base: linked }
      : linked === null ? undefined : inherited;
    const override = await this.linked(page, relationships, 'themeOverride', 'themeOverride', A);
    if (!override) return override === null ? undefined : base;
    const fonts = readDrawingThemeFonts(override.root);
    const colors = override.root.children.some(node => isXml(node, A, 'clrScheme'))
      ? readDrawingThemeColors(override.root) : base?.colors;
    const palette = { colors, formats: formats(override.root, base) };
    return fonts.present ? { part: override.part, fonts, ...palette, base: base?.base }
      : base && { ...base, ...palette };
  }

  async slide(page: number, part: string, relationships: Relationships) {
    const layout = await this.linked(page, relationships, 'slideLayout', 'sldLayout');
    const master = layout?.relationships && await this.linked(page, layout.relationships, 'slideMaster', 'sldMaster');
    const masterTheme = master?.relationships && await this.theme(page, master.relationships);
    const layoutTheme = layout?.relationships && await this.theme(page, layout.relationships, masterTheme);
    const theme = await this.theme(page, relationships, layoutTheme);
    const styles = new DrawingTextStyles(part, { layout: layout ?? undefined, master: master ?? undefined, theme,
      ...await this.presentationStyles(), normalized: this.normalized });
    return { layout, master, theme, styles };
  }

  async notes(page: number, part: string, relationships: Relationships): Promise<DrawingTextStyles> {
    const master = await this.linked(page, relationships, 'notesMaster', 'notesMaster');
    const masterTheme = master?.relationships && await this.theme(page, master.relationships);
    return new DrawingTextStyles(part, { notesMaster: master ?? undefined, theme: await this.theme(page, relationships, masterTheme),
      embeddedFonts: (await this.presentationStyles()).embeddedFonts, normalized: this.normalized });
  }

  async related(page: number, part: string, inherited?: DrawingFontTheme): Promise<DrawingTextStyles> {
    const relationships = await this.relationships(page, part);
    return new DrawingTextStyles(part, { theme: relationships && await this.theme(page, relationships, inherited),
      embeddedFonts: (await this.presentationStyles()).embeddedFonts, normalized: this.normalized });
  }
}
