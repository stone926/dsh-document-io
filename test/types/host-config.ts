import type { Context } from '@deepseek-ai/cordis';
import { Config, DocumentSchema, apply } from '../../src/index.js';
import type { DocumentConfig, PartialDocumentConfig } from '../../src/service-types.js';

declare const ctx: Context;
const config = Config({ enableWorksheetRangeImages: false, maxEmbeddedDepth: 6, maxReadImages: 10, maxReadImageBytes: 16 * 1024 * 1024, workerMemoryLimitMb: 4096 });
apply(ctx, config);
const complete: DocumentConfig = DocumentSchema({});
const supplied: PartialDocumentConfig = complete;
const liveLimit: number = config.grid.maxCellCharacters.get();
apply(ctx, supplied);
void liveLimit;

// @ts-expect-error The Office provider's options are configured on the Host service.
apply(ctx, { kitOptions: { fontFallbacks: [['missing', 'fallback']] } });
