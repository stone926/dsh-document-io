import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { packagePath } from '../package-root.js';

export const ADOBE_GLYPH_LIST_FILE = packagePath('dist', 'assets', 'adobe-glyph-list.json');
export const ZAPF_DINGBATS_GLYPH_LIST_FILE = packagePath('dist', 'assets', 'zapfdingbats-glyph-list.json');
const AGL_SOURCE_SHA256 = 'a3b2f61ced9f3644cc0d4ecde5c59df34ca286c689d9484a43a710a81c466789';
const AGL_GLYPHS_SHA256 = 'c3969367f0da463fc9104f4eab601e10022eb8817e07808ab2917b2db6ff8e43';
const ZD_SOURCE_SHA256 = 'f6394e3cb8a447e84a1dad75d4baaf2aa7f45dc104faf369f4720e1a774ef2dc';
const ZD_GLYPHS_SHA256 = 'a3d195d26c923e9faf5411c1794888c7d54ad0ff4f1bf7eb62b7fab39e09bcbe';
let glyphs: ReadonlyMap<string, string> | undefined;
let dingbats: ReadonlyMap<string, string> | undefined;

function loadGlyphList(): ReadonlyMap<string, string> {
  if (glyphs) return glyphs;
  const record = JSON.parse(readFileSync(ADOBE_GLYPH_LIST_FILE, 'utf8')) as {
    version: string; sourceSha256: string; glyphs: Record<string, string>;
  };
  const digest = createHash('sha256').update(JSON.stringify(record.glyphs)).digest('hex');
  if (record.version !== '2.0' || record.sourceSha256 !== AGL_SOURCE_SHA256 || digest !== AGL_GLYPHS_SHA256) {
    throw new Error('Adobe Glyph List does not match its locked digest.');
  }
  return glyphs = new Map(Object.entries(record.glyphs));
}

function loadDingbatsList(): ReadonlyMap<string, string> {
  if (dingbats) return dingbats;
  const record = JSON.parse(readFileSync(ZAPF_DINGBATS_GLYPH_LIST_FILE, 'utf8')) as {
    version: string; sourceSha256: string; glyphs: Record<string, string>;
  };
  const digest = createHash('sha256').update(JSON.stringify(record.glyphs)).digest('hex');
  if (record.version !== '2.0' || record.sourceSha256 !== ZD_SOURCE_SHA256 || digest !== ZD_GLYPHS_SHA256) {
    throw new Error('Zapf Dingbats Glyph List does not match its locked digest.');
  }
  return dingbats = new Map(Object.entries(record.glyphs));
}

export function isFontPuaTarget(value: unknown): value is string {
  return typeof value === 'string' && value.length > 0 && value.length <= 32 && !/[\p{C}\p{Zl}\p{Zp}\uFFFD]/u.test(value);
}

export function isPostGlyphName(name: unknown): name is string {
  return typeof name === 'string' && /^[A-Za-z0-9._]{1,63}$/.test(name);
}

export type GlyphNameScope = 'agl' | 'zapf-dingbats';
export type GlyphNameKind = 'explicit-unicode' | GlyphNameScope;

function unicodeComponent(component: string, scope: GlyphNameScope): { text: string; kind: GlyphNameKind } | undefined {
  let kind: GlyphNameKind = 'explicit-unicode';
  let groups: string[];
  if (/^uni(?:[0-9A-F]{4})+$/.test(component)) groups = component.slice(3).match(/.{4}/g)!;
  else if (/^u[0-9A-F]{4,6}$/.test(component)) groups = [component.slice(1)];
  else {
    const dingbat = scope === 'zapf-dingbats' && /^a[1-9]\d{0,2}$/.test(component) ? loadDingbatsList().get(component) : undefined;
    const named = dingbat ?? loadGlyphList().get(component);
    if (named === undefined) return;
    kind = dingbat === undefined ? 'agl' : 'zapf-dingbats';
    groups = named.split(' ');
  }
  const codes = groups.map(hex => Number.parseInt(hex, 16));
  if (codes.some(code => code > 0x10ffff || code >= 0xd800 && code <= 0xdfff)) return;
  return { text: String.fromCodePoint(...codes), kind };
}

export function glyphNameMapping(name: unknown, scope: GlyphNameScope = 'agl'): { text: string; kind: GlyphNameKind } | undefined {
  if (!isPostGlyphName(name)) return;
  let text = '';
  let kind: GlyphNameKind = 'explicit-unicode';
  for (const component of name.split('.', 1)[0]!.split('_')) {
    const decoded = unicodeComponent(component, scope);
    if (decoded === undefined) return;
    text += decoded.text;
    if (kind !== 'zapf-dingbats' && decoded.kind !== 'explicit-unicode') kind = decoded.kind;
  }
  return isFontPuaTarget(text) ? { text, kind } : undefined;
}

export function glyphNameToUnicode(name: unknown, scope?: GlyphNameScope): string | undefined {
  return glyphNameMapping(name, scope)?.text;
}
