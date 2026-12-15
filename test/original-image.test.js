import assert from 'node:assert/strict';
import test from 'node:test';
import { crc32 } from 'node:zlib';
import { inspectOriginalImage, sniffOriginalImageMediaType } from '../dist/image/original-image.js';

const fixtures = {
  png: 'iVBORw0KGgoAAAANSUhEUgAAAAMAAAACCAIAAAASFvFNAAAACXBIWXMAAAPoAAAD6AG1e1JrAAAAEklEQVQImWP4z8AAQVDqPwMDAEHSBfsYFwTiAAAAAElFTkSuQmCC',
  jpeg: '/9j/2wBDAAYEBQYFBAYGBQYHBwYIChAKCgkJChQODwwQFxQYGBcUFhYaHSUfGhsjHBYWICwgIyYnKSopGR8tMC0oMCUoKSj/2wBDAQcHBwoIChMKChMoGhYaKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCj/wAARCAACAAMDASIAAhEBAxEB/8QAFQABAQAAAAAAAAAAAAAAAAAAAAf/xAAUEAEAAAAAAAAAAAAAAAAAAAAA/8QAFQEBAQAAAAAAAAAAAAAAAAAABgj/xAAUEQEAAAAAAAAAAAAAAAAAAAAA/9oADAMBAAIRAxEAPwCdABykX//Z',
  progressiveJpeg: '/9j/2wBDAAYEBQYFBAYGBQYHBwYIChAKCgkJChQODwwQFxQYGBcUFhYaHSUfGhsjHBYWICwgIyYnKSopGR8tMC0oMCUoKSj/2wBDAQcHBwoIChMKChMoGhYaKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCj/wgARCAACAAMDASIAAhEBAxEB/8QAFQABAQAAAAAAAAAAAAAAAAAAAAb/xAAVAQEBAAAAAAAAAAAAAAAAAAAFB//aAAwDAQACEAMQAAABnANSP//EABQQAQAAAAAAAAAAAAAAAAAAAAD/2gAIAQEAAQUCf//EABQRAQAAAAAAAAAAAAAAAAAAAAD/2gAIAQMBAT8Bf//EABQRAQAAAAAAAAAAAAAAAAAAAAD/2gAIAQIBAT8Bf//EABQQAQAAAAAAAAAAAAAAAAAAAAD/2gAIAQEABj8Cf//EABQQAQAAAAAAAAAAAAAAAAAAAAD/2gAIAQEAAT8hf//aAAwDAQACAAMAAAAQ/wD/xAAUEQEAAAAAAAAAAAAAAAAAAAAA/9oACAEDAQE/EH//xAAUEQEAAAAAAAAAAAAAAAAAAAAA/9oACAECAQE/EH//xAAUEAEAAAAAAAAAAAAAAAAAAAAA/9oACAEBAAE/EH//2Q==',
  gif: 'R0lGODlhAwACAIAAAExpcQoKCiH5BAUAAAAALAAAAAADAAIAAAICjF8AIfkEBQAAAAAsAAAAAAMAAgCATGlx8PDwAgKMXwA7',
  webp: 'UklGRjwAAABXRUJQVlA4IDAAAADQAQCdASoDAAIAAUAmJaACdLoB+AADsAD+8ut//NgVzXPv9//S4P0uD9Lg/9KQAAA=',
  losslessWebp: 'UklGRhwAAABXRUJQVlA4TA8AAAAvAkAAAAcQ/Y/+ByKi/wEA',
  animatedWebp: 'UklGRogAAABXRUJQVlA4WAoAAAACAAAAAgAAAQAAQU5JTQYAAAD/////AQBBTk1GKgAAAAAAAAAAAAIAAAEAAGQAAAJWUDhMEQAAAC8CQAAAB1CFKlSh/4GI6H8AAEFOTUYqAAAAAAAAAAAAAgAAAQAAZAAAAFZQOEwRAAAALwJAAAAHUPjCF77/gYjofwAA',
};
const fixture = name => Buffer.from(fixtures[name], 'base64');

function pngChunk(type, data) {
  const chunk = Buffer.alloc(data.length + 12);
  chunk.writeUInt32BE(data.length);
  chunk.write(type, 4);
  data.copy(chunk, 8);
  chunk.writeUInt32BE(crc32(chunk.subarray(4, -4)), chunk.length - 4);
  return chunk;
}

function pngFrameControl(sequence) {
  const control = Buffer.alloc(26);
  control.writeUInt32BE(sequence);
  control.writeUInt32BE(3, 4);
  control.writeUInt32BE(2, 8);
  return pngChunk('fcTL', control);
}

test('identifies supported image containers from original bytes and reports actual dimensions and frames', () => {
  const samples = [
    ['png', 'image/png', 1],
    ['jpeg', 'image/jpeg', 1],
    ['progressiveJpeg', 'image/jpeg', 1],
    ['gif', 'image/gif', 2],
    ['webp', 'image/webp', 1],
    ['losslessWebp', 'image/webp', 1],
    ['animatedWebp', 'image/webp', 2],
  ];
  for (const [name, mediaType, frames] of samples) {
    assert.deepEqual(inspectOriginalImage(fixture(name), { maxImagePixels: 6, maxImageDimension: 3 }), {
      mediaType, width: 3, height: 2, sourceWidth: 3, sourceHeight: 2, frames,
    }, name);
    const truncated = fixture(name).subarray(0, -1);
    assert.equal(sniffOriginalImageMediaType(truncated), mediaType, name);
    assert.equal(inspectOriginalImage(truncated, {}), undefined, name);
  }
});

test('checks the declared media type and byte, pixel, and dimension limits', () => {
  const jpeg = fixture('jpeg');
  assert.equal(inspectOriginalImage(jpeg, {}, 'image/png'), undefined);
  assert.equal(inspectOriginalImage(jpeg, {}, 'application/octet-stream').mediaType, 'image/jpeg');
  assert.equal(inspectOriginalImage(jpeg, {}, 'IMAGE/JPG; charset=x').mediaType, 'image/jpeg');
  assert.equal(inspectOriginalImage(Buffer.from('gif89a'), {}), undefined);
  assert.throws(() => inspectOriginalImage(jpeg, { maxImageBytes: jpeg.length - 1 }), { code: 'DOCUMENT_TOO_LARGE' });
  assert.throws(() => inspectOriginalImage(jpeg, { maxMessageImageBytes: jpeg.length - 1 }), { code: 'DOCUMENT_TOO_LARGE' });
  assert.throws(() => inspectOriginalImage(jpeg, { maxImagePixels: 5 }), { code: 'DOCUMENT_TOO_LARGE' });
  assert.throws(() => inspectOriginalImage(jpeg, { maxImageDimension: 2 }), { code: 'DOCUMENT_TOO_LARGE' });
});

test('recognizes a GIF record with aligned zero padding after its trailer', () => {
  const gif = fixture('gif');
  const commentAndTrailer = Buffer.from([0x21, 0xfe, 1, 0x46, 0, 0x3b]);
  const aligned = Buffer.concat([gif.subarray(0, -1), commentAndTrailer, Buffer.alloc(3)]);
  assert.deepEqual(inspectOriginalImage(aligned, {}), inspectOriginalImage(gif, {}));
  assert.equal(inspectOriginalImage(aligned.subarray(0, -1), {}), undefined);
  assert.equal(inspectOriginalImage(Buffer.concat([aligned, Buffer.alloc(4)]), {}), undefined);
  aligned[aligned.length - 1] = 1;
  assert.equal(inspectOriginalImage(aligned, {}), undefined);
});

test('reports EXIF display and stored dimensions without changing the image', () => {
  const tiff = Buffer.from('49492a0008000000010012010300010000000600000000000000', 'hex');
  const exif = Buffer.concat([Buffer.from('Exif\0\0'), tiff]);
  const jpeg = fixture('jpeg');
  const app1 = Buffer.from([0xff, 0xe1, 0, exif.length + 2]);
  const orientedJpeg = Buffer.concat([jpeg.subarray(0, 2), app1, exif, jpeg.subarray(2)]);
  const png = fixture('png');
  const orientedPng = Buffer.concat([png.subarray(0, 33), pngChunk('eXIf', tiff), png.subarray(33)]);
  for (const image of [orientedJpeg, orientedPng]) {
    const before = Buffer.from(image);
    const result = inspectOriginalImage(image, {});
    assert.deepEqual([result.width, result.height, result.sourceWidth, result.sourceHeight, result.orientation], [2, 3, 3, 2, 6]);
    assert.deepEqual(image, before);
  }
});

test('distinguishes an APNG first frame from a separate default PNG image', () => {
  const png = fixture('png');
  const dataChunk = png.indexOf('IDAT') - 4;
  const defaultImage = png.subarray(dataChunk, -12);
  const compressed = defaultImage.subarray(8, -4);
  const oneFrame = Buffer.from([0, 0, 0, 1, 0, 0, 0, 0]);
  const firstFrame = Buffer.concat([png.subarray(0, 33), pngChunk('acTL', oneFrame), pngFrameControl(0), defaultImage, png.subarray(-12)]);
  const separate = Buffer.concat([png.subarray(0, 33), pngChunk('acTL', oneFrame), defaultImage, pngFrameControl(0),
    pngChunk('fdAT', Buffer.concat([Buffer.from([0, 0, 0, 1]), compressed])), png.subarray(-12)]);
  assert.deepEqual([inspectOriginalImage(firstFrame, {}).frames, inspectOriginalImage(firstFrame, {}).defaultIsFirstFrame], [1, true]);
  assert.deepEqual([inspectOriginalImage(separate, {}, 'image/apng').frames, inspectOriginalImage(separate, {}).defaultIsFirstFrame], [1, false]);
  const corrupt = Buffer.from(separate);
  corrupt[corrupt.indexOf('fdAT') + 8] ^= 0xff;
  assert.equal(inspectOriginalImage(corrupt, {}), undefined);
});
