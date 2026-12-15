import type { JsonSchemaNode } from '@deepseek-ai/dsh-tools';
import {
  exportArgumentsSchema,
  exportSchema as exportSchemaJson,
  readArgumentsSchema,
  readBaseSchema as readSchemaJson,
} from '../contracts.js';

export const readBaseSchema = readSchemaJson as unknown as JsonSchemaNode & { oneOf: JsonSchemaNode[] };
export const exportSchema = exportSchemaJson as unknown as JsonSchemaNode;
export const readArguments = readArgumentsSchema;
export const exportArguments = exportArgumentsSchema;
