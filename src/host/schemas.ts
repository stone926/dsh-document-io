import type { JsonSchemaNode } from '@deepseek-ai/dsh-tools';
import {
  exportArgumentsV5Schema,
  exportV5Schema as exportSchemaJson,
  readArgumentsV5Schema,
  readV5Schema as readSchemaJson,
} from '../contracts.js';

export const readV5Schema = readSchemaJson as unknown as JsonSchemaNode & { oneOf: JsonSchemaNode[] };
export const exportV5Schema = exportSchemaJson as unknown as JsonSchemaNode;
export const readArgumentsV5 = readArgumentsV5Schema;
export const exportArgumentsV5 = exportArgumentsV5Schema;
