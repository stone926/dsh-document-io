import { fields, groups, type Field, type FieldKey, type GroupId, type Locale } from './catalog.js';
import { isRecord } from '../../host/values.js';

export const ENTRY = 'document-io';
export const BUNDLE = 'dsh-document-io';
export const ROW_SLOT = 'plugins.row.config';
export const ROW_KEY = BUNDLE + '#' + ENTRY;
export const ACTION_SLOT = 'plugins.detail.actions';

type Value = string | number | boolean;
type Unit = { name: string; factor: number };
export interface Setting extends Field {
  value: Value;
  base: Value;
  defaultValue: Value;
  overridden: boolean;
  min: number;
  max: number;
  english: string;
  units: Unit[];
}

export interface FormState {
  status: string;
  writable: boolean;
  revision?: number;
  value?: unknown;
  base?: unknown;
  user?: unknown;
}

type Operation = { op: 'set'; path: string[]; value: Value } | { op: 'unset'; path: string[] };
export interface Form {
  state: FormState;
  mutate(ops: Operation[], expectedRevision: number): Promise<boolean>;
}
export interface SettingsContext {
  configForms: {
    get(id: string): Pick<Form, 'mutate'> & {
      getSnapshot(): FormState;
      subscribe(listener: () => void): () => void;
    };
    describe(): {
      getSnapshot(): { view?: { namespaces: { ns: string; schema: unknown }[] } };
    };
  };
  locale: {
    resolveText(text: { zh: string; en: string }): string;
  };
}

export interface Snapshot {
  revision: number;
  settings: Map<FieldKey, Setting>;
}

function at(source: unknown, path: string[]) {
  return path.reduce<unknown>((value, key) => isRecord(value) ? value[key] : undefined, source);
}

const bytes = [{ name: 'MiB', factor: 1048576 }, { name: 'KiB', factor: 1024 }, { name: 'B', factor: 1 }];
const time = [{ name: 's', factor: 1000 }, { name: 'ms', factor: 1 }];

function units(field: Field) {
  if (field.key.endsWith('Bytes')) return bytes;
  if (field.key.endsWith('Ms')) return time;
  return [{ name: field.unit ?? '', factor: 1 }];
}

// DSH delivers Schemastery's serialized reference graph alongside the config form.
// Never write through a partially decoded or mismatched version of the form.
export function readSnapshot(state: FormState, schema: unknown): Snapshot | undefined {
  if (state.status !== 'ready' || state.revision === undefined || !isRecord(schema) || !isRecord(schema.refs)) return;
  const refs = schema.refs;
  const settings = new Map<FieldKey, Setting>();
  for (const field of fields) {
    const path = field.key.split('.');
    let node = refs[String(schema.uid)];
    for (const key of path) {
      if (!isRecord(node) || !isRecord(node.dict)) return;
      node = refs[String(node.dict[key])];
    }
    if (!isRecord(node) || !isRecord(node.meta)) return;
    const { min, max, description, default: defaultValue } = node.meta;
    const value = at(state.value, path);
    const base = at(state.base, path) ?? defaultValue;
    if ((typeof value !== 'string' && typeof value !== 'boolean' && typeof value !== 'number')
      || typeof defaultValue !== typeof value || typeof base !== typeof value || typeof description !== 'string') return;
    settings.set(field.key, {
      ...field, value, base: base as Value, defaultValue: defaultValue as Value,
      overridden: at(state.user, path) !== undefined, english: description.replace(/\.$/u, ''),
      min: typeof min === 'number' ? min : 0, max: typeof max === 'number' ? max : Number.MAX_SAFE_INTEGER,
      units: units(field),
    });
  }
  return { revision: state.revision, settings };
}

export function defaultUnit(field: Setting): Unit {
  return field.units.find(unit => Number(field.value) % unit.factor === 0
    && Number(field.defaultValue) >= unit.factor) ?? field.units.at(-1)!;
}

export function present(value: Value, unit: Unit): string {
  if (typeof value !== 'number' || unit.factor === 1) return String(value);
  // MiB and KiB have an exact terminating decimal expansion. Avoid exponential
  // notation for individual bytes and rounding near Number.MAX_SAFE_INTEGER.
  const divisor = BigInt(unit.factor);
  const digits = unit.factor === 1000 ? 3 : Math.log2(unit.factor);
  const whole = BigInt(value) / divisor;
  const remainder = BigInt(value) % divisor;
  if (!remainder) return String(whole);
  const fraction = (remainder * 10n ** BigInt(digits) / divisor).toString().padStart(digits, '0');
  return whole + '.' + fraction.replace(/0+$/, '');
}

export type Edit = { reset: true } | { text: string; factor: number };
export interface Draft {
  source: Snapshot;
  edits: Map<FieldKey, Edit>;
}
type Checked = { value: Value; error?: undefined } | { error: string; value?: undefined };

export function check(field: Setting, edit: Edit, lang: Locale): Checked {
  if ('reset' in edit) return { value: field.base };
  const zh = lang === 'zh';
  const { text, factor } = edit;
  if (field.key === 'recoveryMode') {
    if (text === 'heuristic' || text === 'strict') return { value: text };
    return { error: zh ? '请选择恢复模式' : 'Choose a recovery mode' };
  }
  if (typeof field.value === 'boolean') return { value: text === 'true' };
  if (typeof field.value === 'string') {
    return text.trim() ? { value: text } : { error: zh ? '请输入资源命名空间' : 'Enter a namespace' };
  }
  const parts = /^(\d{1,16})(?:\.(\d{1,20}))?$/.exec(text.trim());
  const invalid = zh ? '请输入非负整数' : 'Enter a non-negative integer';
  if (!parts) return { error: factor === 1 ? invalid : (zh ? '请输入有效的非负数' : 'Enter a valid non-negative number') };
  const decimals = parts[2] ?? '';
  const divisor = 10n ** BigInt(decimals.length);
  const scaled = BigInt(parts[1]! + decimals) * BigInt(factor);
  if (scaled % divisor) {
    if (factor === 1) return { error: invalid };
    const unit = field.units.at(-1)!.name;
    return { error: zh ? '换算成 ' + unit + ' 后须为整数' : 'Enter a whole number of ' + unit };
  }
  const value = Number(scaled / divisor);
  if (!Number.isSafeInteger(value) || value < field.min || value > field.max) {
    const unit = field.units.at(-1)!.name;
    const range = field.min + ' – ' + field.max + (unit ? ' ' + unit : '');
    return { error: (zh ? '允许范围 ' : 'Allowed range ') + range };
  }
  return { value };
}

export function changes(draft: Draft, lang: Locale) {
  const errors = new Map<FieldKey, string>();
  const operations: Operation[] = [];
  const dirty = new Set<FieldKey>();
  for (const [key, edit] of draft.edits) {
    const field = draft.source.settings.get(key)!;
    const result = check(field, edit, lang);
    const path = key.split('.');
    if (result.error !== undefined) errors.set(key, result.error);
    else if ('reset' in edit && field.overridden) operations.push({ op: 'unset', path });
    else if (result.value !== field.value) operations.push({ op: 'set', path, value: result.value });
    else continue;
    dirty.add(key);
  }
  return { dirty, operations, errors };
}

export function resetAll(source: Snapshot): Draft {
  const edits = new Map<FieldKey, Edit>();
  for (const [key, field] of source.settings) if (field.overridden) edits.set(key, { reset: true });
  return { source, edits };
}

export type Filter = GroupId | 'modified';
export function visibleGroups(snapshot: Snapshot, selected: Filter, query: string, dirty: Set<FieldKey>) {
  const words = query.toLowerCase().trim().split(/\s+/u).filter(Boolean);
  return groups.flatMap(group => {
    if (!words.length && selected !== 'modified' && selected !== group.id) return [];
    const sections = group.sections.flatMap(section => {
      const found = section.fields.filter(({ key }) => {
        const field = snapshot.settings.get(key)!;
        if (!words.length) return selected !== 'modified' || field.overridden || dirty.has(key);
        const terms = [group.title, section.title, field.label].flatMap(text => [text.zh, text.en]);
        const index = [...terms, field.key, field.help, field.english, field.unit].join(' ').toLowerCase();
        return words.every(word => index.includes(word));
      });
      return found.length ? [{ ...section, fields: found }] : [];
    });
    return sections.length ? [{ ...group, sections }] : [];
  });
}
