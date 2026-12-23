import type { JsonSchemaNode } from '@deepseek-ai/dsh-tools';
import type exportTemplate from './contracts/export.schema.json';
import type readTemplate from './contracts/read.schema.json';
import { sdkNoteSchema, sdkSourceSchema } from './read-contracts.js';

const string = { type: 'string' };
const integer = { type: 'integer' };
const openObject = <T extends Record<string, unknown>>(properties: T, required: string[] = []) =>
  ({ type: 'object', properties, additionalProperties: true, ...(required.length ? { required } : {}) });

// DSH expands each union arm in the SDK. Keep strict discriminated file/directory
// shapes for the publisher, and project a slim unified object for the public SDK.
export function exportContracts(base: typeof exportTemplate, read: typeof readTemplate) {
  const { source, notes } = read.oneOf.find(b => b.properties.kind.const === 'docio-text')!.properties;
  const { file, directory, ...common } = base.properties;
  const payload = { file, directory };
  const strictProperties = { ...common, source, notes };
  const required = [...base.required, 'source', 'notes'];
  const variants = (Object.keys(payload) as (keyof typeof payload)[]).map(delivery => ({
    ...base,
    properties: { ...strictProperties, delivery: { type: 'string', const: delivery }, [delivery]: payload[delivery] },
    required: [...required, delivery],
  }));
  const { coverage: _coverage, ...sdkCommon } = common;
  const sdk = openObject({
    ...sdkCommon,
    format: string,
    coverage: { type: 'object', additionalProperties: true },
    source: sdkSourceSchema(),
    notes: { type: 'array', items: sdkNoteSchema(notes.items, false) },
    file: openObject({
      path: string,
      bytes: integer,
      sha256: string,
    }, ['path', 'bytes', 'sha256']),
    directory: openObject({
      path: string,
      mainFilePath: { ...string, description: 'Exported main file path' },
      fileCount: integer,
      payloadBytes: integer,
      totalBytes: integer,
    }, ['path', 'fileCount', 'payloadBytes', 'totalBytes']),
    assets: openObject({
      directory: string,
      fileCount: integer,
      bytes: integer,
    }, ['directory', 'fileCount', 'bytes']),
    evidence: openObject({
      directory: string,
      manifestPath: string,
      fileCount: integer,
      bytes: integer,
    }, ['directory', 'manifestPath', 'fileCount', 'bytes']),
  }, required);
  return { sdk: sdk as unknown as JsonSchemaNode, variants: variants as unknown as JsonSchemaNode[] };
}
