import { execFile } from 'node:child_process';
import { createHash } from 'node:crypto';
import { open } from 'node:fs/promises';
import { dirname, isAbsolute, join } from 'node:path';
import { promisify } from 'node:util';

const run = promisify(execFile);
const maxFontBytes = 64 * 1024 ** 2;
const collectionTag = 0x74746366;
const cmapTag = 0x636d6170;

const languages = [
  { charset: 134, language: 'zh-cn', sample: '中文北京航空航天大学', windows: [['simsun.ttc', 'SimSun'], ['simfang.ttf', 'FangSong'], ['simhei.ttf', 'SimHei']],
    darwin: [['Supplemental/Songti.ttc', 'Songti SC'], ['PingFang.ttc', 'PingFang SC']] },
  { charset: 136, language: 'zh-tw', sample: '繁體漢字臺灣學術', windows: [['msjh.ttc', 'Microsoft JhengHei'], ['mingliu.ttc', 'MingLiU']],
    darwin: [['Supplemental/Songti.ttc', 'Songti TC'], ['PingFang.ttc', 'PingFang TC']] },
  { charset: 128, language: 'ja', sample: '日本語ひらがなカタカナ', windows: [['msgothic.ttc', 'MS Gothic'], ['meiryo.ttc', 'Meiryo']],
    darwin: [['ヒラギノ角ゴシック W3.ttc', 'Hiragino Sans'], ['Supplemental/Arial Unicode.ttf', 'Arial Unicode MS']] },
  { charset: 129, language: 'ko', sample: '한국어한글', windows: [['malgun.ttf', 'Malgun Gothic'], ['gulim.ttc', 'Gulim']],
    darwin: [['AppleSDGothicNeo.ttc', 'Apple SD Gothic Neo'], ['Supplemental/Arial Unicode.ttf', 'Arial Unicode MS']] },
] as const;
export const pdfiumCjkLocales = new Map<number, string>(languages.map(({ charset, language }) => [charset, language]));

const baseFonts = [
  [134, /^(?:AdobeSong|AdobeHeiti|GB(?:K|2312)|STSong|STHeiti|N?SimSun|Songti SC|SimHei|FangSong|KaiTi)/i],
  [136, /^(?:AdobeMing|MSung|MHei|MingLiU|PMingLiU|Microsoft JhengHei)/i],
  [128, /^(?:AdobeKoz|Heisei|Hiragino|MS (?:P?Gothic|P?Mincho)|Meiryo|KozMin)/i],
  [129, /^(?:AdobeMyung|HY(?:GoThic|SMyeongJo)|Malgun Gothic|Gulim|Batang)/i],
] as const;

export function cjkCharsetForFontName(name: string) {
  const family = name.replace(/^[A-Z]{6}\+/, '');
  return baseFonts.find(([, aliases]) => aliases.test(family))?.[0];
}

export function unavailableCjkWarnings(locales: Iterable<string>) {
  const list = [...new Set(locales)].sort().join(', ');
  return list ? [`PDFium could not find an installed fallback font for ${list}. Install a system CJK font and restart the document worker.`] : [];
}

export interface PdfiumSystemFace {
  charset: number;
  language: string;
  family: string;
  sha256: string;
  faceIndex: number;
  directory: string;
  data: Buffer;
  tables: Map<number, Buffer>;
  collectionOffset: number | null;
}

interface Candidate { file: string; index?: number; family: string }

async function candidates(language: typeof languages[number]): Promise<Candidate[]> {
  if (process.platform === 'win32') {
    const windows = process.env.SystemRoot ?? process.env.WINDIR;
    return windows && isAbsolute(windows) ? language.windows.map(([file, family]) => ({
      file: join(windows, 'Fonts', file), index: 0, family,
    })) : [];
  }
  if (process.platform === 'darwin') {
    return language.darwin.map(([file, family]) => ({ file: join('/System/Library/Fonts', file), family }));
  }
  if (process.platform !== 'linux') return [];
  try {
    const { stdout } = await run('fc-match', ['--sort', '-f', '%{file}\t%{index}\t%{family}\t%{lang}\n', `sans-serif:lang=${language.language}`],
      { encoding: 'utf8', timeout: 2000, maxBuffer: 512 * 1024, windowsHide: true });
    return stdout.split('\n').flatMap(row => {
      const [file, index, family, locales] = row.split('\t');
      if (!file || !isAbsolute(file) || !/\.(?:otf|ttf|ttc|otc)$/i.test(file) || !index || !/^\d+$/.test(index) || !family ||
          !locales?.split('|').includes(language.language)) return [];
      return [{ file, index: Number(index) % 65536, family: family.split(',')[0]! }];
    }).slice(0, 8);
  } catch { return []; }
}

function sfnt(data: Buffer, offset: number) {
  const tables = new Map<number, Buffer>();
  if (offset + 12 > data.length || ![0x00010000, 0x4f54544f, 0x74727565].includes(data.readUInt32BE(offset))) return tables;
  const count = data.readUInt16BE(offset + 4);
  if (!count || count > 256 || offset + 12 + count * 16 > data.length) return tables;
  for (let index = 0; index < count; index++) {
    const entry = offset + 12 + index * 16;
    const start = data.readUInt32BE(entry + 8), size = data.readUInt32BE(entry + 12);
    if (start + size > data.length) return new Map<number, Buffer>();
    tables.set(data.readUInt32BE(entry), data.subarray(start, start + size));
  }
  return tables;
}

function namedFamily(table: Buffer | undefined, family: string) {
  if (!table || table.length < 6) return false;
  const count = table.readUInt16BE(2), strings = table.readUInt16BE(4);
  for (let entry = 6; entry < 6 + count * 12 && entry + 12 <= table.length; entry += 12) {
    const platform = table.readUInt16BE(entry);
    const id = table.readUInt16BE(entry + 6);
    if (!(platform === 0 || platform === 3) || !(id === 1 || id === 16)) continue;
    const length = table.readUInt16BE(entry + 8), start = strings + table.readUInt16BE(entry + 10);
    if (length % 2 || start + length > table.length) continue;
    const name = Buffer.from(table.subarray(start, start + length)).swap16().toString('utf16le');
    if (name.toLowerCase().startsWith(family.toLowerCase())) return true;
  }
  return false;
}

function cmap4(table: Buffer, point: number) {
  if (table.length < 16 || point > 0xffff) return false;
  const segments = table.readUInt16BE(6) / 2;
  if (!Number.isInteger(segments) || 16 + 8 * segments > table.length) return false;
  for (let segment = 0; segment < segments; segment++) {
    if (point > table.readUInt16BE(14 + segment * 2)) continue;
    const start = table.readUInt16BE(16 + (segments + segment) * 2);
    if (point < start) return false;
    const delta = table.readInt16BE(16 + (segments * 2 + segment) * 2);
    const range = 16 + (segments * 3 + segment) * 2;
    const offset = table.readUInt16BE(range);
    if (!offset) return ((point + delta) & 0xffff) !== 0;
    const glyphOffset = range + offset + (point - start) * 2;
    if (glyphOffset + 2 > table.length) return false;
    const glyph = table.readUInt16BE(glyphOffset);
    return glyph !== 0 && ((glyph + delta) & 0xffff) !== 0;
  }
  return false;
}

function cmap12(table: Buffer, point: number) {
  if (table.length < 16) return false;
  const groups = table.readUInt32BE(12);
  if (16 + groups * 12 > table.length) return false;
  let low = 0, high = groups - 1;
  while (low <= high) {
    const middle = Math.floor((low + high) / 2), group = 16 + middle * 12;
    const start = table.readUInt32BE(group), end = table.readUInt32BE(group + 4);
    if (point < start) high = middle - 1;
    else if (point > end) low = middle + 1;
    else return table.readUInt32BE(group + 8) + point - start !== 0;
  }
  return false;
}

function covers(table: Buffer | undefined, sample: string) {
  if (!table || table.length < 4) return false;
  const count = table.readUInt16BE(2);
  for (let entry = 4; entry < 4 + count * 8 && entry + 8 <= table.length; entry += 8) {
    const platform = table.readUInt16BE(entry), encoding = table.readUInt16BE(entry + 2);
    if (!(platform === 0 || platform === 3 && (encoding === 1 || encoding === 10))) continue;
    const start = table.readUInt32BE(entry + 4);
    if (start + 8 > table.length) continue;
    const format = table.readUInt16BE(start);
    if (format !== 4 && format !== 12) continue;
    const length = format === 4 ? table.readUInt16BE(start + 2) : table.readUInt32BE(start + 4);
    if (start + length > table.length) continue;
    const subtable = table.subarray(start, start + length);
    const glyph = format === 4 ? cmap4 : cmap12;
    if ([...sample].every(character => glyph(subtable, character.codePointAt(0)!))) return true;
  }
  return false;
}

async function readFont(path: string) {
  const file = await open(path, 'r');
  try {
    const info = await file.stat();
    const { size } = info;
    if (!info.isFile() || size < 12 || size > maxFontBytes) return;
    const data = Buffer.allocUnsafe(size);
    for (let offset = 0; offset < size;) {
      const { bytesRead } = await file.read(data, offset, size - offset, offset);
      if (!bytesRead) return;
      offset += bytesRead;
    }
    return data;
  } finally { await file.close(); }
}

export async function discoverPdfiumCjkFaces() {
  const files = new Map<string, Promise<Buffer | undefined>>();
  const faces: PdfiumSystemFace[] = [];
  const missing: string[] = [];
  for (const [language, choices] of await Promise.all(languages.map(async language => [language, await candidates(language)] as const))) {
    const { charset, sample } = language;
    let selected: PdfiumSystemFace | undefined;
    for (const { file, index, family } of choices) {
      if (!files.has(file)) files.set(file, readFont(file).catch(() => undefined));
      const data = await files.get(file);
      if (!data) continue;
      const collection = data.readUInt32BE(0) === collectionTag;
      const count = collection ? data.readUInt32BE(8) : 1;
      if (!Number.isSafeInteger(count) || count > 256 || collection && 12 + count * 4 > data.length) continue;
      for (let faceIndex = index ?? 0; faceIndex < count && (index === undefined || faceIndex === index); faceIndex++) {
        const offset = collection ? data.readUInt32BE(12 + faceIndex * 4) : 0;
        const tables = sfnt(data, offset);
        if (collection && index === undefined && !namedFamily(tables.get(0x6e616d65), family)) continue;
        if (!covers(tables.get(cmapTag), sample)) continue;
        selected = { charset, language: language.language, family, data, tables, faceIndex, directory: dirname(file),
          sha256: createHash('sha256').update(data).digest('hex'), collectionOffset: collection ? offset : null };
        break;
      }
      if (selected) break;
    }
    if (selected) faces.push(selected);
    else missing.push(language.language);
  }
  return { faces, missing };
}

export function fontFaceIdentity({ charset, language, family, faceIndex, sha256 }: PdfiumSystemFace) {
  return { charset, language, family, faceIndex, sha256 };
}
