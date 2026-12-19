// MS-OSHARED Hyperlink Object. Read only in-record strings and file/URL
// monikers. No resolution of external files, COM components or URLs.
export function binaryHyperlink(data: Buffer) {
  if (data.length < 8 || data.readUInt32LE(0) !== 2) return;
  const flags = data.readUInt32LE(4);
  let offset = 8;
  const string = (byteLength = false) => {
    if (offset + 4 > data.length) return;
    const size = data.readUInt32LE(offset) * (byteLength ? 1 : 2);
    offset += 4;
    if (!size || size % 2 || offset + size > data.length) return;
    const end = offset + size;
    let stop = offset;
    while (stop < end && data.readUInt16LE(stop)) stop += 2;
    if (stop === end) return;
    const text = data.toString('utf16le', offset, stop);
    offset = end;
    // MS-OSHARED 2.3.7.6 permits an additional 24 bytes after the
    // terminator, with a fixed serial GUID and version.
    if (stop + 2 !== end && (!byteLength || stop + 26 !== end
      || data.toString('hex', stop + 2, stop + 18) !== '795881f43b1d7f48af2c825dc4852763'
      || data.readUInt32LE(stop + 18) !== 0)) return;
    if (!/[\ud800-\udfff]/u.test(text)) return text;
  };
  const display = flags & 0x10 ? string() : undefined;
  if (flags & 0x10 && display === undefined) return;
  if (flags & 0x80 && string() === undefined) return;
  let target: string | undefined;
  if (flags & 1) {
    if (flags & 0x100) target = string();
    else {
      const clsid = data.toString('hex', offset, offset + 16);
      offset += 16;
      if (clsid === 'e0c9ea79f9bace118c8200aa004ba90b') target = string(true);
      else if (clsid === '0303000000000000c000000000000046') {
        if (offset + 6 > data.length) return;
        const parents = data.readUInt16LE(offset), length = data.readUInt32LE(offset + 2);
        offset += 6;
        if (parents > 256 || !length || offset + length + 28 > data.length) return;
        if (data[offset + length - 1] !== 0) return;
        const path = data.subarray(offset, offset + length - 1);
        offset += length + 24;
        const size = data.readUInt32LE(offset);
        offset += 4;
        if (size) {
          if (size < 6 || size % 2 || offset + size > data.length || data.readUInt32LE(offset) !== size - 6) return;
          target = data.toString('utf16le', offset + 6, offset + size).replace(/\0$/u, '');
          offset += size;
        } else if (path.every(byte => byte < 128)) target = path.toString('ascii');
        if (target) target = '..\\'.repeat(parents) + target;
      } else return;
    }
  }
  if (flags & 1 && !target) return;
  const location = flags & 8 ? string() : undefined;
  if (flags & 8 && location === undefined) return;
  if (flags & 0x20) offset += 16;
  if (flags & 0x40) offset += 8;
  if (offset !== data.length) return;
  if (target || location) return { target, location, display, external: Boolean(target) };
}
