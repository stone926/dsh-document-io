import type { JsonSchemaNode } from '@deepseek-ai/dsh-tools';
import {
  exportArgumentsSchema,
  exportSchema as exportSchemaJson,
  imageReadSchema,
  readArgumentsSchema,
  readTextSchema,
} from '../contracts.js';

export const exportSchema = exportSchemaJson as unknown as JsonSchemaNode;
export const readArguments = readArgumentsSchema;
export const exportArguments = exportArgumentsSchema;
export { imageReadSchema, readTextSchema };
