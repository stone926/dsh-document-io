import { copyFile } from 'node:fs/promises';
import { openCfb } from '../dist/cfb/cfb-file.js';

export async function hideLegacyFixtureSheet(source, target) {
  await copyFile(source, target);
  const cfb = openCfb(target, { writable: true });
  try {
    const stream = cfb.stream('Workbook');
    if (!stream) throw new Error('Legacy workbook fixture has no Workbook stream');
    const data = stream.read(0, stream.size);
    for (let offset = 0; offset + 4 <= data.length;) {
      const kind = data.readUInt16LE(offset), start = offset + 4;
      const end = start + data.readUInt16LE(offset + 2);
      if (kind === 0x000a || end > data.length) break;
      if (kind === 0x0085 && data.toString('ascii', start + 8, end) === 'Sheet1') {
        stream.write(start + 4, Buffer.from([2]));
        return;
      }
      offset = end;
    }
    throw new Error('Legacy workbook fixture has no BIFF Sheet1 metadata');
  } finally {
    cfb.close();
  }
}
