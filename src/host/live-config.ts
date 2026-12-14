import Schema from '@deepseek-ai/schemastery';
import { Config as DocumentSchema, type DocumentConfig, type PartialDocumentConfig, resolveConfig } from '../config.js';
import { isRecord } from './values.js';

type References<T> = { [K in keyof T]: T[K] extends object ? References<T[K]> : { get(): T[K] } };
export type LiveConfig = References<DocumentConfig>;

// Only declared leaves belong to Settings. In particular a patch of one grid
// option must preserve its sibling and any unrelated entries in the profile.
function editable(node: Schema): Schema {
  if (node.type !== 'object') return node.volatile();
  const form = Schema.object(Object.fromEntries(
    Object.entries(node.dict!).map(([name, child]) => [name, editable(child)]),
  ));
  form.meta = { ...node.meta };
  return form;
}

export const Config = editable(DocumentSchema) as Schema<PartialDocumentConfig, LiveConfig>;

function snapshot(schema: Schema, value: object): Record<string, unknown> {
  return Object.fromEntries(Object.entries(schema.dict!).map(([name, child]) => {
    const field: unknown = Reflect.get(value, name);
    if (isRecord(field)) {
      if (child.type === 'object') return [name, snapshot(child, field)];
      if (typeof field.get === 'function') return [name, field.get()];
    }
    return [name, field];
  }));
}

export function currentConfig(input: LiveConfig | PartialDocumentConfig): DocumentConfig {
  return resolveConfig(snapshot(Config, input));
}
