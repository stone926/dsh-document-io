import iconv from 'iconv-lite';

export const GDI_CHARSET_ANSI = 0;
export const GDI_CHARSET_DEFAULT = 1;
export const GDI_CHARSET_SYMBOL = 2;
export const GDI_CHARSET_SHIFTJIS = 128;
export const GDI_CHARSET_HANGEUL = 129;
export const GDI_CHARSET_JOHAB = 130;
export const GDI_CHARSET_GB2312 = 134;
export const GDI_CHARSET_CHINESEBIG5 = 136;
export const GDI_CHARSET_GREEK = 161;
export const GDI_CHARSET_TURKISH = 162;
export const GDI_CHARSET_VIETNAMESE = 163;
export const GDI_CHARSET_HEBREW = 177;
export const GDI_CHARSET_ARABIC = 178;
export const GDI_CHARSET_BALTIC = 186;
export const GDI_CHARSET_RUSSIAN = 204;
export const GDI_CHARSET_THAI = 222;
export const GDI_CHARSET_EASTEUROPE = 238;

const CHARSET_TO_ENCODING = new Map<number, string>([
  [GDI_CHARSET_ANSI, 'win1252'],
  [GDI_CHARSET_SHIFTJIS, 'shift_jis'],
  [GDI_CHARSET_HANGEUL, 'cp949'],
  [GDI_CHARSET_JOHAB, 'cp949'],
  [GDI_CHARSET_GB2312, 'gb18030'],
  [GDI_CHARSET_CHINESEBIG5, 'big5-hkscs'],
  [GDI_CHARSET_GREEK, 'win1253'],
  [GDI_CHARSET_TURKISH, 'win1254'],
  [GDI_CHARSET_VIETNAMESE, 'win1258'],
  [GDI_CHARSET_HEBREW, 'win1255'],
  [GDI_CHARSET_ARABIC, 'win1256'],
  [GDI_CHARSET_BALTIC, 'win1257'],
  [GDI_CHARSET_RUSSIAN, 'win1251'],
  [GDI_CHARSET_THAI, 'win874'],
  [GDI_CHARSET_EASTEUROPE, 'win1250'],
]);

const CHARSET_TO_CODEPAGE = new Map<number, number>([
  [GDI_CHARSET_ANSI, 1252],
  [GDI_CHARSET_SHIFTJIS, 932],
  [GDI_CHARSET_HANGEUL, 949],
  [GDI_CHARSET_JOHAB, 1361],
  [GDI_CHARSET_GB2312, 936],
  [GDI_CHARSET_CHINESEBIG5, 950],
  [GDI_CHARSET_GREEK, 1253],
  [GDI_CHARSET_TURKISH, 1254],
  [GDI_CHARSET_VIETNAMESE, 1258],
  [GDI_CHARSET_HEBREW, 1255],
  [GDI_CHARSET_ARABIC, 1256],
  [GDI_CHARSET_BALTIC, 1257],
  [GDI_CHARSET_RUSSIAN, 1251],
  [GDI_CHARSET_THAI, 874],
  [GDI_CHARSET_EASTEUROPE, 1250],
]);

export function codePageForCharset(charset: number): number | undefined {
  return CHARSET_TO_CODEPAGE.get(charset);
}

const CJK_BASE_FONTS: readonly [number, string, RegExp][] = [
  [GDI_CHARSET_GB2312, 'zh-cn', /(?:^(?:AdobeSong|AdobeHeiti|AdobeFangsong|AdobeKaiti|GB(?:K|2312)|ST(?:Song|Heiti|Fangsong|Kaiti|Xihei|Zhongsong|Xingkai|Xinwei|Liti|Hupo|Caiyun)|N?SimSun|Songti SC|PingFang SC|SimHei|SimKai|SimLi|SimYou|FangSong|KaiTi|Microsoft\s*YaHei|MSYH|DengXian|FZ[A-Za-z]|HY[A-Za-z]|Source\s*Han\s*(?:Sans|Serif)\s*(?:SC|CN)|Noto\s*(?:Sans|Serif)\s*CJK\s*SC|WenQuanYi|AR\s*PL\s*U(?:Ming|Kai)|宋体|新宋体|黑体|楷体|仿宋|微软雅黑|等线|华文|方正|汉仪|隶书|幼圆|小标宋|锐字)|(?:_GB(?:K|2312))$)/i],
  [GDI_CHARSET_CHINESEBIG5, 'zh-tw', /^(?:AdobeMing|MSung|MHei|MingLiU|PMingLiU|Microsoft\s*JhengHei|Songti TC|PingFang TC|DFKai|BiauKai|Source\s*Han\s*(?:Sans|Serif)\s*(?:TC|TW|HK)|Noto\s*(?:Sans|Serif)\s*CJK\s*(?:TC|HK)|細明體|新細明體|微軟正黑體|標楷體)/i],
  [GDI_CHARSET_SHIFTJIS, 'ja', /^(?:AdobeKoz|Heisei|Hiragino|MS\s*(?:P?Gothic|P?Mincho|UI\s*Gothic)|Yu\s*(?:Gothic|Mincho)|Meiryo|KozMin|KozGo|IPA(?:ex)?(?:Gothic|Mincho)|Source\s*Han\s*(?:Sans|Serif)\s*(?:JP|K)?$|Noto\s*(?:Sans|Serif)\s*CJK\s*JP|FOT-|ＭＳ\s*(?:ゴシック|明朝)|游ゴシック|游明朝|メイリオ|ヒラギノ)/i],
  [GDI_CHARSET_HANGEUL, 'ko', /^(?:AdobeMyung|HY(?:GoThic|SMyeongJo)|Malgun\s*Gothic|Gulim|Dotum|Batang|Gungsuh|Nanum|Apple\s*SD\s*Gothic\s*Neo|Source\s*Han\s*(?:Sans|Serif)\s*KR|Noto\s*(?:Sans|Serif)\s*CJK\s*KR|맑은\s*고딕|굴림|바탕|돋움)/i],
];

const ASCII_CJK_ALIASES: ReadonlyMap<string, string> = new Map([
  ['宋体', 'SimSun'],
  ['新宋体', 'NSimSun'],
  ['黑体', 'SimHei'],
  ['仿宋', 'FangSong'],
  ['仿宋_gb2312', 'FangSong'],
  ['楷体', 'KaiTi'],
  ['楷体_gb2312', 'KaiTi'],
  ['微软雅黑', 'Microsoft YaHei'],
  ['等线', 'DengXian'],
  ['隶书', 'LiSu'],
  ['幼圆', 'YouYuan'],
  ['华文宋体', 'STSong'],
  ['华文仿宋', 'STFangsong'],
  ['华文楷体', 'STKaiti'],
  ['华文黑体', 'STHeiti'],
  ['华文细黑', 'STXihei'],
  ['华文中宋', 'STZhongsong'],
  ['华文行楷', 'STXingkai'],
  ['华文新魏', 'STXinwei'],
  ['华文隶书', 'STLiti'],
  ['华文琥珀', 'STHupo'],
  ['华文彩云', 'STCaiyun'],
  ['方正舒体', 'FZShuTi'],
  ['方正姚体', 'FZYaoti'],
  ['細明體', 'MingLiU'],
  ['新細明體', 'PMingLiU'],
  ['微軟正黑體', 'Microsoft JhengHei'],
  ['標楷體', 'DFKai-SB'],
  ['맑은 고딕', 'Malgun Gothic'],
  ['굴림', 'Gulim'],
  ['바탕', 'Batang'],
  ['돋움', 'Dotum'],
  ['メイリオ', 'Meiryo'],
  ['游ゴシック', 'Yu Gothic'],
  ['游明朝', 'Yu Mincho'],
]);

const FAMILY_EQUIVALENT_GROUPS: readonly (readonly string[])[] = [
  ['simsun', '宋体', 'nsimsun', '新宋体', 'stsong', '华文宋体', 'songti sc', 'source han serif cn', 'source han serif sc', 'noto serif cjk sc', 'ar pl uming cn'],
  ['fangsong', '仿宋', 'fangsong_gb2312', '仿宋_gb2312', 'stfangsong', '华文仿宋', 'adobe fangsong std r', 'adobe 仿宋 std r', 'simsun', '宋体', 'noto serif cjk sc'],
  ['kaiti', '楷体', 'kaiti_gb2312', '楷体_gb2312', 'simkai', 'stkaiti', '华文楷体', 'kaiti sc', 'ar pl ukai cn', 'noto serif cjk sc'],
  ['simhei', '黑体', 'stheiti', '华文黑体', 'stxihei', '华文细黑', 'microsoft yahei', '微软雅黑', 'dengxian', '等线', 'pingfang sc', 'heiti sc', 'source han sans sc', 'source han sans cn', 'noto sans cjk sc', 'wenquanyi zen hei'],
  ['mingliu', '細明體', 'pmingliu', '新細明體', 'songti tc', 'source han serif tc', 'noto serif cjk tc'],
  ['microsoft jhenghei', '微軟正黑體', 'pingfang tc', 'source han sans tc', 'noto sans cjk tc'],
  ['ms gothic', 'ms pgothic', 'meiryo', 'メイリオ', 'yu gothic', '游ゴシック', 'hiragino sans', 'ipaexgothic', 'noto sans cjk jp'],
  ['ms mincho', 'ms pmincho', 'yu mincho', '游明朝', 'hiragino mincho pron', 'ipaexmincho', 'noto serif cjk jp'],
  ['malgun gothic', '맑은 고딕', 'gulim', '굴림', 'dotum', '돋움', 'apple sd gothic neo', 'nanumgothic', 'noto sans cjk kr'],
  ['batang', '바탕', 'nanummyeongjo', 'noto serif cjk kr'],
  ['times new roman', 'times', 'timesnewromanpsmt', 'times-roman', 'liberation serif', 'nimbus roman', 'dejavu serif', 'noto serif'],
  ['arial', 'helvetica', 'arialmt', 'microsoft sans serif', 'geneva', 'liberation sans', 'nimbus sans', 'dejavu sans', 'noto sans'],
  ['courier new', 'courier', 'couriernewpsmt', 'liberation mono', 'nimbus mono ps', 'dejavu sans mono', 'noto sans mono'],
  ['calibri', 'carlito', 'liberation sans', 'dejavu sans'],
  ['cambria', 'caladea', 'liberation serif', 'dejavu serif'],
  ['book antiqua', 'palatino', 'palatino linotype', 'urw palladio l', 'tex gyre pagella', 'liberation serif'],
  ['cambria math', 'stix two math', 'stixgeneral', 'latin modern math', 'segoe ui symbol', 'noto sans math', 'dejavu sans'],
];

const GROUP_LOOKUP = new Map<string, readonly string[]>();
for (const group of FAMILY_EQUIVALENT_GROUPS) {
  for (const name of group) GROUP_LOOKUP.set(name, group);
}

export function stripSubsetPrefix(name: string): string {
  return name.replace(/^[A-Z]{6}\+/, '');
}

export function normalizeFontName(name: string): string {
  return stripSubsetPrefix(name)
    .replace(/\0.*$/, '')
    .replace(/^(?:@)/, '')
    .replace(/,\s*(?:bold|italic|bolditalic|bold\s+italic|regular|medium|light)$/i, '')
    .replace(/-(?:regular|bold|italic|bolditalic|mt|psmt|ps-boldmt|ps-italicmt|ps-bolditalicmt)$/i, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

export function cjkCharsetForFontName(name: string): number | undefined {
  const family = stripSubsetPrefix(name).trim();
  if (!family) return undefined;
  return CJK_BASE_FONTS.find(([, , pattern]) => pattern.test(family))?.[0];
}

export function cjkLocaleForFontName(name: string): string | undefined {
  const family = stripSubsetPrefix(name).trim();
  if (!family) return undefined;
  return CJK_BASE_FONTS.find(([, , pattern]) => pattern.test(family))?.[1];
}

export function asciiAliasForCjkFont(name: string): string | undefined {
  const key = normalizeFontName(name);
  const direct = ASCII_CJK_ALIASES.get(key);
  if (direct) return direct;
  if (/仿宋/.test(name)) return 'FangSong';
  if (/楷体/.test(name)) return 'KaiTi';
  if (/黑体/.test(name)) return 'SimHei';
  if (/宋体|小标宋/.test(name)) return 'SimSun';
  if (/雅黑/.test(name)) return 'Microsoft YaHei';
  if (/等线/.test(name)) return 'DengXian';
  return undefined;
}

export function fontFamilyAliases(name: string): string[] {
  const normalized = normalizeFontName(name);
  const group = GROUP_LOOKUP.get(normalized);
  if (group) return [...group];
  const ascii = asciiAliasForCjkFont(name);
  if (ascii) {
    const aliasGroup = GROUP_LOOKUP.get(ascii.toLowerCase());
    if (aliasGroup) return [normalized, ...aliasGroup];
    return [normalized, ascii.toLowerCase()];
  }
  return [normalized];
}

export function fontFamiliesMatch(requested: string, actual: string): boolean {
  const a = normalizeFontName(requested);
  const b = normalizeFontName(actual);
  if (!a || !b) return false;
  if (a === b) return true;
  if (a.replace(/\s+/g, '') === b.replace(/\s+/g, '')) return true;
  const asciiA = ASCII_CJK_ALIASES.get(a)?.toLowerCase();
  const asciiB = ASCII_CJK_ALIASES.get(b)?.toLowerCase();
  if (asciiA && (asciiA === b || asciiA === asciiB)) return true;
  if (asciiB && asciiB === a) return true;
  return false;
}

function looksLikeGbk(bytes: Buffer): boolean {
  let pairs = 0;
  for (let i = 0; i < bytes.length; i++) {
    const b = bytes[i]!;
    if (b < 0x80) continue;
    if (i + 1 >= bytes.length) return false;
    const next = bytes[i + 1]!;
    if (b >= 0x81 && b <= 0xfe && next >= 0x40 && next <= 0xfe && next !== 0x7f) {
      pairs++;
      i++;
    } else return false;
  }
  return pairs > 0;
}

function looksLikeShiftJis(bytes: Buffer): boolean {
  let pairs = 0;
  for (let i = 0; i < bytes.length; i++) {
    const b = bytes[i]!;
    if (b < 0x80) continue;
    if (b >= 0xa1 && b <= 0xdf) { pairs++; continue; }
    if (i + 1 >= bytes.length) return false;
    const next = bytes[i + 1]!;
    if (((b >= 0x81 && b <= 0x9f) || (b >= 0xe0 && b <= 0xfc)) && ((next >= 0x40 && next <= 0x7e) || (next >= 0x80 && next <= 0xfc))) {
      pairs++;
      i++;
    } else return false;
  }
  return pairs > 0;
}

function decodeStrictUtf8(bytes: Buffer): string | undefined {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    return undefined;
  }
}

export function decodePdfFontNameBytes(bytes: Buffer): string {
  const utf8 = decodeStrictUtf8(bytes);
  if (utf8 !== undefined) return utf8;
  const asciiHint = bytes.toString('latin1');
  if (/_GB(?:K|2312)/i.test(asciiHint) || looksLikeGbk(bytes)) {
    const gbk = iconv.decode(bytes, 'gb18030');
    if (!gbk.includes('\ufffd')) return gbk;
  }
  if (looksLikeShiftJis(bytes)) {
    const sjis = iconv.decode(bytes, 'shift_jis');
    if (!sjis.includes('\ufffd')) return sjis;
  }
  const big5 = iconv.decode(bytes, 'big5-hkscs');
  if (!big5.includes('\ufffd')) return big5;
  return asciiHint;
}

export function decodeGdiFaceName(bytes: Buffer, charset: number): string {
  const nul = bytes.indexOf(0);
  const raw = nul >= 0 ? bytes.subarray(0, nul) : bytes;
  if (!raw.length) return '';
  if (!raw.some(b => b >= 0x80)) return raw.toString('ascii').trim();
  const mapped = CHARSET_TO_ENCODING.get(charset);
  if (mapped && charset !== GDI_CHARSET_ANSI && charset !== GDI_CHARSET_DEFAULT) {
    const decoded = iconv.decode(raw, mapped).trim();
    if (decoded && !decoded.includes('\ufffd')) return decoded;
  }
  if (looksLikeGbk(raw)) {
    const gbk = iconv.decode(raw, 'gb18030').trim();
    if (gbk && !gbk.includes('\ufffd')) return gbk;
  }
  if (looksLikeShiftJis(raw)) {
    const sjis = iconv.decode(raw, 'shift_jis').trim();
    if (sjis && !sjis.includes('\ufffd')) return sjis;
  }
  return iconv.decode(raw, mapped ?? 'win1252').trim();
}

export function decodeGdiText(bytes: Buffer, charset: number, faceName?: string): string {
  if (!bytes.length) return '';
  if (!bytes.some(b => b >= 0x80)) return bytes.toString('ascii');
  let encoding = CHARSET_TO_ENCODING.get(charset);
  if ((!encoding || charset === GDI_CHARSET_ANSI || charset === GDI_CHARSET_DEFAULT) && faceName) {
    const hinted = cjkCharsetForFontName(faceName);
    if (hinted !== undefined) encoding = CHARSET_TO_ENCODING.get(hinted);
  }
  if (!encoding && looksLikeGbk(bytes)) encoding = 'gb18030';
  return iconv.decode(bytes, encoding ?? 'win1252');
}
