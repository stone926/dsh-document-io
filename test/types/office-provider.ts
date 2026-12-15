import type { OfficeKit } from '@deepseek-ai/dsh-office-kit';
import type { OfficeSourceKey } from '@deepseek-ai/dsh-office-kit/types';
import type { OfficeProvider } from '../../src/office/office-provider.js';

type Capability = 'convert' | 'convertTo' | 'recalculate' | 'renderImages';
type Request<K extends Capability> = Parameters<OfficeProvider[K]>[0];
type BrandedRequest<K extends Capability> = Request<K> & { source: { key: OfficeSourceKey } };
type Compatible<K extends Capability> = BrandedRequest<K> extends Parameters<OfficeKit[K]>[0]
  ? Awaited<ReturnType<OfficeKit[K]>> extends Awaited<ReturnType<OfficeProvider[K]>> ? true : false : false;
const compatible: { [K in Capability]: Compatible<K> } = { convert: true, convertTo: true, recalculate: true, renderImages: true };
void compatible;
