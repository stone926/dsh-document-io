import type { Fiber } from '@deepseek-ai/cordis';

export function createFiberTeardownCheck(fiber: Fiber): () => boolean {
  const activation = fiber.inertia;
  return () => {
    const { uid, inertia } = fiber;
    return uid === null || (inertia !== undefined && inertia !== activation);
  };
}
