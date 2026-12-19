import type { JsonSchemaNode } from '@deepseek-ai/dsh-tools';
import type exportTemplate from './contracts/export.schema.json';
import type readTemplate from './contracts/read.schema.json';

// DSH expands each union arm in the SDK. Only the publisher needs the
// discriminated file/directory shapes, derived from the same payload fields.
export function exportContracts(base: typeof exportTemplate, read: typeof readTemplate) {
  const { source, notes } = read.oneOf.find(b => b.properties.kind.const === 'docio-text')!.properties;
  const { file, directory, ...common } = base.properties;
  const payload = { file, directory };
  const properties = { ...common, source, notes };
  const required = [...base.required, 'source', 'notes'];
  const sdk = { ...base, properties: { ...properties, ...payload }, required };
  const variants = (Object.keys(payload) as (keyof typeof payload)[]).map(delivery => ({
    ...base,
    properties: { ...properties, delivery: { type: 'string', const: delivery }, [delivery]: payload[delivery] },
    required: [...required, delivery],
  }));
  return { sdk: sdk as unknown as JsonSchemaNode, variants: variants as unknown as JsonSchemaNode[] };
}
