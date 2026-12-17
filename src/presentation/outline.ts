import type { DocioNavigationValue } from '../read-window-types.js';
import type { FrozenReading } from '../reading-navigation.js';
import { createOutline } from '../view/outline.js';
import { planNavigation, type NavigationOptions } from './navigation.js';

export function planOutline(frozen: FrozenReading, options: NavigationOptions): Promise<DocioNavigationValue> {
  return planNavigation(
    frozen,
    { kind: 'docio-outline', mode: 'outline', hits: createOutline(frozen, { allowImageGuidance: options.disclosure?.allowImageGuidance })(options.offset) },
    options,
  );
}
