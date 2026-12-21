import type { JsonSchemaNode } from '@deepseek-ai/dsh-tools';
import type exportTemplate from './contracts/export.schema.json';
import type readTemplate from './contracts/read.schema.json';

// DSH expands each union arm in the SDK. Only the publisher needs the
// discriminated file/directory/batch shapes, derived from the same payload fields.
export function exportContracts(base: typeof exportTemplate, read: typeof readTemplate) {
  const { source, notes } = read.oneOf.find(b => b.properties.kind.const === 'docio-text')!.properties;
  const { file, directory, batch, ...common } = base.properties;
  const payload = { file, directory };
  const withSource = { ...common, source, notes };
  // Single-file and directory receipts carry one source; a batch aggregates many
  // task sources into `batch.tasks`, so only its shared envelope is required.
  const sdk = { ...base, properties: { ...common, source, notes, file, directory, batch }, required: [...base.required, 'notes'] };
  const variants = [
    ...(Object.keys(payload) as (keyof typeof payload)[]).map(delivery => ({
      ...base,
      properties: { ...withSource, delivery: { type: 'string', const: delivery }, [delivery]: payload[delivery] },
      required: [...base.required, 'source', 'notes', delivery],
    })),
    {
      ...base,
      properties: { ...common, notes, delivery: { type: 'string', const: 'batch' }, batch },
      required: [...base.required, 'notes', 'batch'],
    },
  ];
  return { sdk: sdk as unknown as JsonSchemaNode, variants: variants as unknown as JsonSchemaNode[] };
}
