export interface SvgTransform {
  a: number;
  b: number;
  c: number;
  d: number;
  e: number;
  f: number;
}

export const IDENTITY_TRANSFORM: SvgTransform = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 };

export function multiplyTransform(left: SvgTransform, right: SvgTransform): SvgTransform {
  return {
    a: left.a * right.a + left.b * right.c,
    b: left.a * right.b + left.b * right.d,
    c: left.c * right.a + left.d * right.c,
    d: left.c * right.b + left.d * right.d,
    e: left.e * right.a + left.f * right.c + right.e,
    f: left.e * right.b + left.f * right.d + right.f,
  };
}

export function isIdentityTransform(t: SvgTransform): boolean {
  return Math.abs(t.a - 1) < 1e-6 && Math.abs(t.b) < 1e-6 && Math.abs(t.c) < 1e-6
    && Math.abs(t.d - 1) < 1e-6 && Math.abs(t.e) < 1e-6 && Math.abs(t.f) < 1e-6;
}

// SetWorldTransform and ModifyWorldTransform use the same six-component
// matrix. Both text extraction and SVG playback compose it in record order.
export function emfTransform(t: SvgTransform, record: Buffer) {
  const type = record.readUInt32LE(0);
  if (record.length < (type === 36 ? 36 : 32)) return;
  const value = {
    a: record.readFloatLE(8), b: record.readFloatLE(12), c: record.readFloatLE(16),
    d: record.readFloatLE(20), e: record.readFloatLE(24), f: record.readFloatLE(28),
  };
  const mode = type === 36 ? record.readUInt32LE(32) : 4;
  if (mode === 1) return { ...IDENTITY_TRANSFORM };
  if (mode === 2) return multiplyTransform(value, t);
  if (mode === 3) return multiplyTransform(t, value);
  if (mode === 4) return value;
}
