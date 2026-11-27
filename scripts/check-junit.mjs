import { readFile } from 'node:fs/promises';
import { SaxesParser } from 'saxes';

const [, , report, minimumString] = process.argv;
const minimum = Number(minimumString);
if (!report || !Number.isSafeInteger(minimum) || minimum < 1) {
  throw new Error('Usage: node scripts/check-junit.mjs <junit-report> <minimum-test-count>');
}

const counts = { testcase: 0, skipped: 0, failure: 0, error: 0 };
const parser = new SaxesParser();
parser.on('opentag', ({ name }) => {
  if (Object.hasOwn(counts, name)) counts[name]++;
});
parser.write(await readFile(report, 'utf8')).close();
if (counts.testcase < minimum || counts.skipped || counts.failure || counts.error) {
  throw new Error(`${report}: expected at least ${minimum} passing tests, found ${JSON.stringify(counts)}`);
}
