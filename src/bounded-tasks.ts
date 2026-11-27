export const FILE_TASKS = 8;

type Start = (task: () => Promise<void>) => Promise<void>;

export async function boundedTasks<Result>(limit: number, produce: (start: Start) => Promise<Result>): Promise<Result> {
  const running = new Set<Promise<void>>();
  let failed = false;
  let failure: unknown;
  const fail = (error: unknown) => {
    if (!failed) {
      failed = true;
      failure = error;
    }
  };
  const start: Start = async task => {
    while (!failed && running.size >= limit) await Promise.race(running);
    if (failed) throw failure;
    const run: Promise<void> = task().then(undefined, fail).finally(() => { running.delete(run); });
    running.add(run);
  };
  let result: Result | undefined;
  try {
    result = await produce(start);
  } catch (error) {
    fail(error);
  }
  while (running.size) await Promise.all(running);
  if (failed) throw failure;
  return result as Result;
}

export function eachBounded<Item>(items: Iterable<Item>, limit: number, work: (item: Item) => Promise<void>): Promise<void> {
  return boundedTasks(limit, async start => {
    for (const item of items) await start(() => work(item));
  });
}
