import { planStaticImage, type StaticImageLimits } from './office-static-image.js';

export type WordImageLimits = StaticImageLimits;
export type { StaticImagePlan as WordImagePlan } from './office-static-image.js';

export function planWordImage(data: Buffer, limits: WordImageLimits, metafileRenderer: boolean) {
  return planStaticImage(data, limits, { metafileRenderer });
}
