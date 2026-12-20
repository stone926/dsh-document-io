import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { docx, relationships, R } from './word-docx-fixture.js';
import { makePptx } from './host-document-fixture.js';

export function wave() {
  // PCM mono, 8 kHz, two silent samples.
  return Buffer.from('524946462600000057415645666d74201000000001000100401f0000401f00000100080064617461020000008080', 'hex');
}

export function wordWithMedia(bytes = wave()) {
  return docx('<w:p><w:r><w:t>Listen to the recording</w:t></w:r></w:p>', {
    rels: [['recording', R + 'audio', 'media/sound.wav'], ['duplicate', R + 'audio', 'media/sound.wav'],
      ['remote', R + 'audio', 'https://example.org/external.wav', true]],
    contentTypes: { 'word/media/sound.wav': 'audio/wav' },
    extra: { 'word/media/sound.wav': bytes, 'word/media/orphan.wav': bytes },
  });
}

export function slidesWithMedia(bytes = wave(), shapeTree) {
  const files = unzipSync(makePptx([{ text: 'One', shapeTree }, { text: 'Two', shapeTree }]));
  files['ppt/media/audio1.wav'] = bytes;
  files['[Content_Types].xml'] = strToU8(strFromU8(files['[Content_Types].xml']).replace('</Types>',
    '<Default Extension="wav" ContentType="audio/wav"/></Types>'));
  const rels = relationships([['audio', R + 'audio', '../media/audio1.wav'],
    ['duplicate', 'http://schemas.microsoft.com/office/2007/relationships/media', '../media/audio1.wav'],
    ['external', R + 'video', 'https://example.org/preview.mp4', true]]);
  for (const slide of [1, 2]) {
    files['ppt/slides/_rels/slide' + slide + '.xml.rels'] = strToU8(rels);
    const path = 'ppt/slides/slide' + slide + '.xml';
    files[path] = strToU8(strFromU8(files[path]).replace('</p:sld>',
      '<p:transition><p:sndAc><p:stSnd><p:snd xmlns:r="' + R.slice(0, -1) + '" r:embed="audio"/></p:stSnd></p:sndAc></p:transition></p:sld>'));
  }
  return Buffer.from(zipSync(files));
}
