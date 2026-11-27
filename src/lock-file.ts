import { setTimeout as sleep } from 'node:timers/promises';

export async function retryLockOpen<T>(
  read: () => Promise<T>,
  wait: (ms: number) => Promise<void> = sleep,
): Promise<T> {
  for (let attempt = 0; ; attempt++) {
    try {
      return await read();
    } catch (error) {
      const failure = error as NodeJS.ErrnoException | null;
      if (process.platform !== 'win32' || failure?.code !== 'EPERM' || failure.syscall !== 'open' || attempt >= 6) {
        throw error;
      }
      await wait(5 * (attempt + 1));
    }
  }
}
