import { execFile } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync } from 'node:fs';
import { open, readdir, stat } from 'node:fs/promises';
import { homedir } from 'node:os';
import { dirname, extname, isAbsolute, join } from 'node:path';
import { promisify } from 'node:util';
import { cjkCharsetForFontName, fontFamilyAliases, normalizeFontName } from './font-charset.js';
import { extractTtcFace, parseCmap, readFontCmap, readFontFileMetadata, sfntTableBuffers, type SfntCmap, type SfntFaceHeader } from './font-sfnt.js';

const execFileAsync = promisify(execFile);
const FONT_EXT = /\.(?:ttf|otf|ttc|otc)$/i;
const MAX_FONT_FILE_BYTES = 128 * 1024 ** 2;
const MAX_INDEXED_FILES = 20_000;
const MAX_SCAN_DEPTH = 8;

export interface CatalogFontFace extends SfntFaceHeader {
  path: string;
  directory: string;
  normalizedNames: string[];
}

export interface LoadedFontFace {
  face: CatalogFontFace;
  data: Buffer;
  standaloneTtf: Buffer | undefined;
  tables: Map<number, Buffer>;
  sha256: string;
}

const MATH_SYMBOL_FALLBACKS = [
  'cambria math', 'stix two math', 'stixgeneral', 'segoe ui symbol', 'latin modern math',
  'opensymbol', 'apple symbols', 'symbola', 'noto sans math', 'noto sans symbols 2',
  'noto sans symbols', 'dejavu sans', 'arial unicode ms', 'segoe ui emoji', 'noto color emoji',
];

const CJK_FALLBACK_SPECS = [
  {
    charset: 134,
    language: 'zh-cn',
    sample: '中文北京航空航天大学',
    preferred: ['simsun', '宋体', 'simfang', 'fangsong', '仿宋', 'simhei', '黑体', 'microsoft yahei', '微软雅黑', 'dengxian', '等线', 'songti sc', 'pingfang sc', 'source han sans sc', 'source han serif cn', 'noto sans cjk sc', 'noto serif cjk sc', 'wenquanyi zen hei', 'ar pl uming cn'],
  },
  {
    charset: 136,
    language: 'zh-tw',
    sample: '繁體漢字臺灣學術',
    preferred: ['microsoft jhenghei', '微軟正黑體', 'mingliu', '細明體', 'pmingliu', 'songti tc', 'pingfang tc', 'source han sans tc', 'noto sans cjk tc', 'noto serif cjk tc'],
  },
  {
    charset: 128,
    language: 'ja',
    sample: '日本語ひらがなカタカナ',
    preferred: ['ms gothic', 'meiryo', 'yu gothic', 'hiragino sans', 'ipaexgothic', 'noto sans cjk jp', 'source han sans jp', 'arial unicode ms'],
  },
  {
    charset: 129,
    language: 'ko',
    sample: '한국어한글',
    preferred: ['malgun gothic', '맑은 고딕', 'gulim', 'apple sd gothic neo', 'nanumgothic', 'noto sans cjk kr', 'source han sans kr', 'arial unicode ms'],
  },
] as const;

export const CJK_LOCALE_BY_CHARSET = new Map<number, string>(CJK_FALLBACK_SPECS.map(item => [item.charset, item.language]));

async function existingDirectories(candidates: readonly (string | undefined)[]): Promise<string[]> {
  const seen = new Set<string>();
  const out: string[] = [];
  for (const candidate of candidates) {
    if (!candidate || !isAbsolute(candidate)) continue;
    const key = process.platform === 'win32' ? candidate.toLowerCase() : candidate;
    if (seen.has(key)) continue;
    seen.add(key);
    if (!existsSync(candidate)) continue;
    try {
      const info = await stat(candidate);
      if (info.isDirectory()) out.push(candidate);
    } catch {}
  }
  return out;
}

async function discoverOfficeVendorDirsWindows(): Promise<string[]> {
  const roots = [
    process.env.ProgramFiles,
    process.env['ProgramFiles(x86)'],
    process.env.CommonProgramFiles,
    process.env['CommonProgramFiles(x86)'],
  ].filter((value): value is string => Boolean(value && isAbsolute(value)));
  const found: string[] = [];
  for (const root of roots) {
    found.push(
      join(root, 'Microsoft Office', 'root', 'vfs', 'Fonts', 'private'),
      join(root, 'Microsoft Shared', 'EQUATION'),
      join(root, 'Common Files', 'Microsoft Shared', 'EQUATION'),
      join(root, 'LibreOffice', 'share', 'fonts', 'truetype'),
    );
    const officeDir = join(root, 'Microsoft Office');
    if (existsSync(officeDir)) {
      try {
        for (const entry of await readdir(officeDir, { withFileTypes: true })) {
          if (entry.isDirectory() && /^Office\d+$/i.test(entry.name)) {
            found.push(join(officeDir, entry.name, 'Fonts'));
          }
        }
      } catch {}
    }
  }
  return found;
}

export async function platformFontDirectories(extraDirectories: readonly string[] = []): Promise<string[]> {
  const home = homedir();
  const candidates: (string | undefined)[] = [...extraDirectories];
  if (process.platform === 'win32') {
    const winDir = process.env.SystemRoot ?? process.env.WINDIR;
    const localAppData = process.env.LOCALAPPDATA;
    if (winDir) candidates.push(join(winDir, 'Fonts'));
    if (localAppData) candidates.push(join(localAppData, 'Microsoft', 'Windows', 'Fonts'));
    candidates.push(...await discoverOfficeVendorDirsWindows());
  } else if (process.platform === 'darwin') {
    candidates.push(
      '/System/Library/Fonts',
      '/System/Library/Fonts/Supplemental',
      '/Library/Fonts',
      '/Library/Fonts/Microsoft',
      home ? join(home, 'Library', 'Fonts') : undefined,
      '/Applications/Microsoft Word.app/Contents/Resources/DFonts',
      '/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts',
      '/Applications/Microsoft Excel.app/Contents/Resources/DFonts',
      '/Applications/LibreOffice.app/Contents/Resources/fonts/truetype',
    );
  } else if (process.platform === 'linux') {
    candidates.push(
      '/usr/share/fonts',
      '/usr/local/share/fonts',
      '/usr/share/X11/fonts/TTF',
      '/usr/share/X11/fonts/OTF',
      home ? join(home, '.local', 'share', 'fonts') : undefined,
      home ? join(home, '.fonts') : undefined,
    );
  }
  return existingDirectories(candidates);
}

async function collectFontFiles(directories: readonly string[]): Promise<string[]> {
  const files: string[] = [];
  const seen = new Set<string>();
  const queue: { dir: string; depth: number }[] = directories.map(dir => ({ dir, depth: 0 }));
  while (queue.length && files.length < MAX_INDEXED_FILES) {
    const { dir, depth } = queue.shift()!;
    let entries;
    try {
      entries = await readdir(dir, { withFileTypes: true });
    } catch { continue; }
    for (const entry of entries) {
      if (files.length >= MAX_INDEXED_FILES) break;
      const full = join(dir, entry.name);
      if (entry.isDirectory()) {
        if (depth < MAX_SCAN_DEPTH) queue.push({ dir: full, depth: depth + 1 });
      } else if (entry.isFile() && FONT_EXT.test(entry.name)) {
        const key = process.platform === 'win32' ? full.toLowerCase() : full;
        if (!seen.has(key)) {
          seen.add(key);
          files.push(full);
        }
      }
    }
  }
  return files;
}

async function linuxFontconfigFiles(): Promise<string[]> {
  if (process.platform !== 'linux') return [];
  try {
    const { stdout } = await execFileAsync('fc-list', [':', 'file'], {
      encoding: 'utf8',
      timeout: 3000,
      maxBuffer: 2 * 1024 * 1024,
      windowsHide: true,
    });
    const seen = new Set<string>();
    const out: string[] = [];
    for (const rawLine of stdout.split('\n')) {
      const file = rawLine.replace(/:.*$/, '').trim();
      if (!file || !isAbsolute(file) || !FONT_EXT.test(extname(file)) || seen.has(file)) continue;
      seen.add(file);
      out.push(file);
      if (out.length >= MAX_INDEXED_FILES) break;
    }
    return out;
  } catch {
    return [];
  }
}

export async function readBoundedFontFile(path: string, maxBytes = MAX_FONT_FILE_BYTES): Promise<Buffer | undefined> {
  let handle: Awaited<ReturnType<typeof open>> | undefined;
  try {
    handle = await open(path, 'r');
    const info = await handle.stat();
    if (!info.isFile() || info.size < 12 || info.size > maxBytes) return undefined;
    const data = Buffer.allocUnsafe(info.size);
    let offset = 0;
    while (offset < info.size) {
      const { bytesRead } = await handle.read(data, offset, info.size - offset, offset);
      if (!bytesRead) return undefined;
      offset += bytesRead;
    }
    return data;
  } catch {
    return undefined;
  } finally {
    await handle?.close().catch(() => undefined);
  }
}

export class FontCatalog {
  private indexed: Promise<CatalogFontFace[]> | undefined;
  private readonly byName = new Map<string, CatalogFontFace[]>();
  private readonly cmaps = new Map<string, Promise<SfntCmap | undefined>>();
  private readonly fileBytes = new Map<string, Promise<Buffer | undefined>>();
  private readonly directories: readonly string[];

  constructor(extraDirectories: readonly string[] = []) {
    this.directories = [...extraDirectories];
  }

  private async buildIndex(): Promise<CatalogFontFace[]> {
    const dirs = await platformFontDirectories(this.directories);
    const [dirFiles, fcFiles] = await Promise.all([
      collectFontFiles(dirs),
      linuxFontconfigFiles(),
    ]);
    const merged: string[] = [];
    const seen = new Set<string>();
    for (const file of [...dirFiles, ...fcFiles]) {
      const key = process.platform === 'win32' ? file.toLowerCase() : file;
      if (!seen.has(key)) {
        seen.add(key);
        merged.push(file);
        if (merged.length >= MAX_INDEXED_FILES) break;
      }
    }
    const faces: CatalogFontFace[] = [];
    const batchSize = 24;
    for (let i = 0; i < merged.length; i += batchSize) {
      const slice = merged.slice(i, i + batchSize);
      const batch = await Promise.all(slice.map(async file => ({ file, headers: await readFontFileMetadata(file) })));
      for (const { file, headers } of batch) {
        const directory = dirname(file);
        for (const header of headers) {
          const nameSet = new Set<string>();
          for (const raw of [...header.families, ...header.fullNames, ...header.postScriptNames]) {
            const norm = normalizeFontName(raw);
            if (norm) nameSet.add(norm);
          }
          const normalizedNames = [...nameSet];
          const entry: CatalogFontFace = { ...header, path: file, directory, normalizedNames };
          faces.push(entry);
          for (const name of normalizedNames) {
            let list = this.byName.get(name);
            if (!list) this.byName.set(name, list = []);
            list.push(entry);
          }
        }
      }
    }
    return faces;
  }

  async allFaces(): Promise<readonly CatalogFontFace[]> {
    return this.indexed ??= this.buildIndex();
  }

  async cmapOf(face: CatalogFontFace): Promise<SfntCmap | undefined> {
    const key = `${face.path}#${face.faceIndex}`;
    let pending = this.cmaps.get(key);
    if (!pending) {
      pending = readFontCmap(face.path, face.faceIndex);
      this.cmaps.set(key, pending);
    }
    return pending;
  }

  async findExact(family: string, options: { symbolOnly?: boolean; weight?: number; italic?: boolean } = {}): Promise<CatalogFontFace | undefined> {
    await this.allFaces();
    const target = normalizeFontName(family);
    if (!target) return undefined;
    const direct = this.byName.get(target) ?? [];
    const candidates = direct.length ? direct : this.findCompactMatch(target);
    const filtered = options.symbolOnly ? candidates.filter(f => f.isSymbol) : candidates;
    if (!filtered.length) return undefined;
    return this.pickStyle(filtered, options.weight, options.italic);
  }

  private findCompactMatch(target: string): CatalogFontFace[] {
    const compact = target.replace(/\s+/g, '');
    const out: CatalogFontFace[] = [];
    for (const [name, list] of this.byName) {
      if (name.replace(/\s+/g, '') === compact) out.push(...list);
    }
    return out;
  }

  private pickStyle(faces: readonly CatalogFontFace[], weight = 400, italic = false): CatalogFontFace {
    return [...faces].sort((a, b) => {
      const italicDiff = Number(a.italic !== italic) - Number(b.italic !== italic);
      if (italicDiff) return italicDiff;
      const weightDiff = Math.abs(a.weight - weight) - Math.abs(b.weight - weight);
      if (weightDiff) return weightDiff;
      const ttfPref = Number(a.collectionOffset !== null) - Number(b.collectionOffset !== null);
      if (ttfPref) return ttfPref;
      return a.faceIndex - b.faceIndex;
    })[0]!;
  }

  async findAlias(family: string, options: { weight?: number; italic?: boolean } = {}): Promise<CatalogFontFace | undefined> {
    const exact = await this.findExact(family, options);
    if (exact) return exact;
    for (const alias of fontFamilyAliases(family)) {
      const match = await this.findExact(alias, options);
      if (match) return match;
    }
    return undefined;
  }

  async findCovering(codePoints: readonly number[], options: { preferredFamilies?: readonly string[]; symbolMath?: boolean } = {}): Promise<CatalogFontFace | undefined> {
    const faces = await this.allFaces();
    const targets = [...new Set(codePoints.filter(cp => cp > 0x20))];
    if (!targets.length) return undefined;
    const orderedCandidates: CatalogFontFace[] = [];
    const seen = new Set<string>();
    const pushFace = (face: CatalogFontFace) => {
      const key = `${face.path}#${face.faceIndex}`;
      if (!seen.has(key)) {
        seen.add(key);
        orderedCandidates.push(face);
      }
    };
    const families = [
      ...(options.preferredFamilies ?? []),
      ...(options.symbolMath ? MATH_SYMBOL_FALLBACKS : []),
    ];
    for (const fam of families) {
      for (const alias of fontFamilyAliases(fam)) {
        for (const face of this.byName.get(alias) ?? []) pushFace(face);
      }
    }
    for (const face of orderedCandidates) {
      if (!face.hasUnicode) continue;
      const cmap = await this.cmapOf(face);
      if (cmap && targets.every(cp => cmap.covers(cp))) return face;
    }
    let best: { face: CatalogFontFace; hits: number } | undefined;
    let scanned = 0;
    for (const face of faces) {
      if (!face.hasUnicode || face.isSymbol) continue;
      const key = `${face.path}#${face.faceIndex}`;
      if (seen.has(key)) continue;
      if (++scanned > 200) break;
      const cmap = await this.cmapOf(face);
      if (!cmap) continue;
      let hits = 0;
      for (const cp of targets) if (cmap.covers(cp)) hits++;
      if (hits === targets.length) return face;
      if (hits > 0 && (!best || hits > best.hits)) best = { face, hits };
    }
    return best?.face;
  }

  async loadFace(face: CatalogFontFace, extractStandalone = false): Promise<LoadedFontFace | undefined> {
    let pending = this.fileBytes.get(face.path);
    if (!pending) {
      pending = readBoundedFontFile(face.path);
      this.fileBytes.set(face.path, pending);
    }
    const data = await pending;
    if (!data) return undefined;
    const tables = sfntTableBuffers(data, face.collectionOffset ?? 0);
    if (!tables.size) return undefined;
    const standaloneTtf = extractStandalone
      ? (face.collectionOffset === null ? data : extractTtcFace(data, face.faceIndex))
      : undefined;
    const sha256 = createHash('sha256').update(data).digest('hex');
    return { face, data, standaloneTtf, tables, sha256 };
  }

  async discoverCjkFaces(): Promise<{ faces: { charset: number; language: string; loaded: LoadedFontFace }[]; missing: string[] }> {
    const all = await this.allFaces();
    const result: { charset: number; language: string; loaded: LoadedFontFace }[] = [];
    const missing: string[] = [];
    for (const spec of CJK_FALLBACK_SPECS) {
      let chosen: CatalogFontFace | undefined;
      for (const name of spec.preferred) {
        const list = this.byName.get(name) ?? [];
        for (const face of list) {
          if (!face.hasUnicode) continue;
          const cmap = await this.cmapOf(face);
          if (cmap?.coversAll(spec.sample)) { chosen = face; break; }
        }
        if (chosen) break;
      }
      if (!chosen) {
        for (const face of all) {
          if (!face.hasUnicode) continue;
          const matchesLocale = face.families.some(fam => cjkCharsetForFontName(fam) === spec.charset);
          if (!matchesLocale) continue;
          const cmap = await this.cmapOf(face);
          if (cmap?.coversAll(spec.sample)) { chosen = face; break; }
        }
      }
      if (!chosen) {
        for (const face of all) {
          if (!face.hasUnicode || face.isSymbol) continue;
          const cmap = await this.cmapOf(face);
          if (cmap?.coversAll(spec.sample)) { chosen = face; break; }
        }
      }
      if (chosen) {
        const loaded = await this.loadFace(chosen, true);
        if (loaded) {
          result.push({ charset: spec.charset, language: spec.language, loaded });
          continue;
        }
      }
      missing.push(spec.language);
    }
    return { faces: result, missing };
  }

  async discoverUnicodeSymbolFallback(): Promise<LoadedFontFace | undefined> {
    const face = await this.findCovering([0x22ef, 0x2032, 0x2264, 0x2265, 0x221e, 0x03b1, 0x2192], { symbolMath: true });
    return face ? this.loadFace(face, true) : undefined;
  }

  clearBytesCache(): void {
    this.fileBytes.clear();
  }
}

let sharedCatalog: FontCatalog | undefined;
export function sharedFontCatalog(): FontCatalog {
  return sharedCatalog ??= new FontCatalog();
}

export function resetSharedFontCatalog(): void {
  sharedCatalog = undefined;
}
