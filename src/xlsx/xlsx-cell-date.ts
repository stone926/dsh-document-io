export type ExcelDateSystem = '1900' | '1904';
export type ExcelDateFormat = 'date' | 'duration';

const DAY_MS = 86_400_000;
const EPOCHS = { '1900': Date.UTC(1899, 11, 30), '1904': Date.UTC(1904, 0, 1) };
const UNKNOWN_FORMAT = 'unknown-format-';

export function unknownExcelFormat(id: number): string { return `${UNKNOWN_FORMAT}${id}`; }

type DateSelector = (value: number) => ExcelDateFormat | undefined;
interface FormatSection { kind?: ExcelDateFormat; condition?: (value: number) => boolean }

export function excelDateFormat(format: string): DateSelector | undefined {
  if (format.startsWith(UNKNOWN_FORMAT)) {
    const id = Number(format.slice(UNKNOWN_FORMAT.length));
    return (id >= 27 && id <= 36 || id >= 50 && id <= 58) ? () => 'date' : undefined;
  }
  const sections: FormatSection[] = [{}];
  const tokens = /"[^"]*"|\\[\s\S]|_[\s\S]|\*[\s\S]|\[[^\]]*\]|[;dmyhs]/gi;
  for (const [token] of format.matchAll(tokens)) {
    const section = sections.at(-1)!;
    if (token === ';') {
      if (sections.length === 3) break;
      sections.push({});
    } else if (/^\[[<>=]/.test(token)) {
      const match = /^\[(<>|>=|<=|[<>=])([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)\]$/i.exec(token);
      if (!match || section.condition) return;
      const threshold = Number(match[2]);
      switch (match[1]) {
        case '<>': section.condition = value => value !== threshold; break;
        case '=': section.condition = value => value === threshold; break;
        case '<': section.condition = value => value < threshold; break;
        case '>': section.condition = value => value > threshold; break;
        case '<=': section.condition = value => value <= threshold; break;
        case '>=': section.condition = value => value >= threshold; break;
      }
    } else if (/^\[(?:h{1,2}|m{1,2}|s{1,2})\]$/i.test(token)) section.kind = 'duration';
    else if (token.length === 1) section.kind ??= 'date';
  }
  if (!sections.some(section => section.kind)) return;
  if (sections.some(section => section.condition)) {
    return value => sections.find(section => !section.condition || section.condition(value))?.kind;
  }
  return value => {
    if (sections.length === 1 || value > 0) return sections[0]?.kind;
    if (value < 0) return sections[1]?.kind;
    return (sections.length === 3 ? sections[2] : sections[0])?.kind;
  };
}

export function validIsoDate(value: string): boolean {
  if (/^PT(?=\d)(?:\d+H)?(?:\d+M)?(?:\d+(?:\.\d+)?S)?$/.test(value)) return true;
  const match = /^(?:(\d{4})-(\d{2})-(\d{2})(?:T(?=\d)|(?=Z|[+-]|$)))?(?:(\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?)?(?:Z|[+-](?:[01]\d|2[0-3]):[0-5]\d)?$/.exec(value);
  if (!match) return false;
  const [, year, month, day, hour, minute, second] = match;
  if (year === undefined && hour === undefined) return false;
  if (hour !== undefined && (Number(hour) > 23 || Number(minute) > 59 || Number(second ?? 0) > 59)) return false;
  if (year === undefined) return true;
  const date = new Date(0);
  date.setUTCFullYear(Number(year), Number(month) - 1, Number(day));
  return Number(year) >= 1 && date.getUTCFullYear() === Number(year)
    && date.getUTCMonth() === Number(month) - 1 && date.getUTCDate() === Number(day);
}

function pad(value: number): string { return String(value).padStart(2, '0'); }

function timeText(milliseconds: number, duration = false): string {
  const seconds = Math.floor(milliseconds / 1000);
  const hour = Math.floor(seconds / 3600);
  const fraction = milliseconds % 1000;
  const time = `${duration ? hour : pad(hour)}:${pad(Math.floor(seconds / 60) % 60)}:${pad(seconds % 60)}`;
  return fraction ? `${time}.${String(fraction * 1000).padStart(6, '0')}` : time;
}

function roundMilliseconds(value: number): number {
  const floor = Math.floor(value);
  return value - floor === 0.5 ? floor + floor % 2 : Math.round(value);
}

export function normalizeExcelDate(raw: string, system: ExcelDateSystem, format: ExcelDateFormat): string | undefined {
  const value = Number(raw);
  if (!Number.isFinite(value)) return undefined;
  let day = Math.floor(value);
  let ms = roundMilliseconds((value - day) * DAY_MS);
  if (ms === DAY_MS) { day++; ms = 0; }
  if (format === 'duration') {
    if (Math.abs(day) >= 1_000_000_000) return undefined;
    const days = day ? `${day} ${Math.abs(day) === 1 ? 'day' : 'days'}, ` : '';
    return days + timeText(ms, true);
  }
  if (value >= 0 && value < 1 && day === 0) return timeText(ms);
  if (system === '1900' && value > 0 && value < 60) day++;
  const date = new Date(EPOCHS[system] + day * DAY_MS);
  if (!(date.getUTCFullYear() >= 1 && date.getUTCFullYear() <= 9999)) return undefined;
  return `${date.toISOString().slice(0, 10)}T${timeText(ms)}`;
}
