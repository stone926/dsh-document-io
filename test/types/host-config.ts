import type { Context } from '@deepseek-ai/cordis';
import { Config, apply } from '../../src/index.js';
import { DEFAULTS } from '../../src/document-service.js';
import type { DocumentConfig } from '../../src/service-types.js';

declare const ctx: Context;
const config = Config({ enableWorksheetRangeImages: false });
apply(ctx, config);
const supplied: Partial<DocumentConfig> = config;
const complete: DocumentConfig = { ...DEFAULTS, ...config };
void [supplied, complete];

// @ts-expect-error The Office provider's options are configured on the Host service.
apply(ctx, { kitOptions: { fontFallbacks: [['missing', 'fallback']] } });
