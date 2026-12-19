import {
  exportArgumentsSchema,
  exportSdkSchema,
  imageReadSchema,
  readArgumentsSchema,
  readTextSchema,
} from '../contracts.js';

export const readArguments = readArgumentsSchema;
export const exportArguments = exportArgumentsSchema;
export { exportSdkSchema, imageReadSchema, readTextSchema };
