import sharp from 'sharp';

async function readImagePixels(source) {
  const { data, info: { width, height } } = await sharp(source).toColourspace('srgb').ensureAlpha().raw().toBuffer({ resolveWithObject: true });
  return { data, width, height };
}

export async function imageHasVariation(source) {
  const { data } = await readImagePixels(source);
  for (let index = 4; index < data.length; index += 4) {
    if (data[index] !== data[0] || data[index + 1] !== data[1] || data[index + 2] !== data[2]) return true;
  }
  return false;
}

export async function rangePixelCounts(source) {
  const { data, height, width } = await readImagePixels(source);
  const counts = { width, height, pixels: width * height, opaque: 0, yellow: 0, purple: 0, black: 0, red: 0 };
  for (let index = 0; index < data.length; index += 4) {
    if (data[index + 3] <= 240) continue;
    const r = data[index], g = data[index + 1], b = data[index + 2];
    counts.opaque++;
    if (r > 230 && g > 230 && b < 60) counts.yellow++;
    if (r >= 160 && r <= 225 && g >= 100 && g <= 185 && b > 225) counts.purple++;
    if (Math.max(r, g, b) < 70) counts.black++;
    if (r > 230 && g < 60 && b < 60) counts.red++;
  }
  return counts;
}
