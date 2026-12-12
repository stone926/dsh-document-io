import type { JsonSchemaNode } from '@deepseek-ai/dsh-tools';
import {
  exportArgumentsV6Schema,
  exportV6Schema as exportSchemaJson,
  readArgumentsV6Schema,
  readV5Schema as readSchemaJson,
} from '../contracts.js';

export const readV5Schema = readSchemaJson as unknown as JsonSchemaNode & { oneOf: JsonSchemaNode[] };
export const exportV6Schema = exportSchemaJson as unknown as JsonSchemaNode;
export const readArgumentsV6 = readArgumentsV6Schema;
export const exportArgumentsV6 = exportArgumentsV6Schema;
