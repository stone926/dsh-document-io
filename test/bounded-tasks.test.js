import test from 'node:test';
import assert from 'node:assert/strict';
import { boundedTasks, eachBounded } from '../dist/bounded-tasks.js';

const pause = ms => new Promise(resolve => setTimeout(resolve, ms));

test('bounded tasks keep at most the limit in flight and finish every started task', async () => {
  let running = 0, peak = 0, finished = 0, started = 0;
  const result = await boundedTasks(3, async start => {
    for (let index = 0; index < 20; index++) {
      await start(async () => {
        started++; running++; peak = Math.max(peak, running);
        await pause(index % 4);
        running--; finished++;
      });
      assert.ok(started - finished <= 3);
    }
    return 'produced';
  });
  assert.equal(result, 'produced');
  assert.equal(peak, 3);
  assert.equal(finished, 20);
});

test('the first failure stops further tasks and is thrown after the tasks in flight settle', async () => {
  const events = [];
  await assert.rejects(eachBounded(Array.from({ length: 30 }, (_, index) => index), 4, async index => {
    events.push(`start ${index}`);
    await pause(index === 2 ? 1 : 15);
    if (index === 2) throw new Error('second failure is not reported');
    if (index === 5) throw new Error('later failure');
    events.push(`end ${index}`);
  }), { message: 'second failure is not reported' });
  const startedTasks = events.filter(event => event.startsWith('start')).length;
  assert.ok(startedTasks < 30, 'no task starts after a failure');
  for (const event of events.filter(event => event.startsWith('start'))) {
    const index = Number(event.split(' ')[1]);
    assert.ok(index === 2 || index === 5 || events.includes(`end ${index}`), event);
  }
});

test('a failing producer waits for its started tasks', async () => {
  let finished = 0;
  await assert.rejects(boundedTasks(2, async start => {
    await start(async () => { await pause(20); finished++; });
    await start(async () => { await pause(20); finished++; });
    throw new Error('producer failed');
  }), { message: 'producer failed' });
  assert.equal(finished, 2);
});

test('a producer that starts nothing returns its result', async () => {
  assert.deepEqual(await boundedTasks(4, async () => [1, 2]), [1, 2]);
  await eachBounded([], 4, async () => { throw new Error('unreachable'); });
});
