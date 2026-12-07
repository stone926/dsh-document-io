import type { Context } from '@deepseek-ai/cordis';
import { Config, apply } from '../../src/index.js';
import { DEFAULTS } from '../../src/document-service.js';
import type { DocumentConfig, PartialDocumentConfig } from '../../src/service-types.js';

declare const ctx: Context;
const config = Config({ enableWorksheetRangeImages: false, maxEmbeddedDepth: 6, maxReadImages: 10, maxReadImageBytes: 16 * 1024 * 1024, workerMemoryLimitMb: 4096 });
apply(ctx, config);
const supplied: PartialDocumentConfig = config;
const complete: DocumentConfig = { ...DEFAULTS, ...config };
void [supplied, complete];

// @ts-expect-error The Office provider's options are configured on the Host service.
apply(ctx, { kitOptions: { fontFallbacks: [['missing', 'fallback']] } });
