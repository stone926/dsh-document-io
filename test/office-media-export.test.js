import assert from 'node:assert/strict';
import test from 'node:test';
import { join } from 'node:path';
import { readFile, writeFile, stat } from 'node:fs/promises';
import { mediaHeaderMatches, matchesMediaContainer } from '../dist/image/media-containers.js';
import { hostHarness } from './host-document-fixture.js';
import { wave, wordWithMedia, slidesWithMedia } from './office-media-fixture.js';
import { validFileExtensions } from '../dist/export/capabilities.js';
import { parseResourceUri } from '../dist/resource-uri.js';

test('Word and presentation media originals preserve bytes and deduplicate internal relationships', async t => {
  const h = await hostHarness(t);
  for (const [ext, file] of [['docx', wordWithMedia()], ['pptx', slidesWithMedia()]]) {
    const path = 'talk.' + ext;
    await writeFile(join(h.directory, path), file);
    const root = 'docio://' + path + '/versions/1/';
    const body = await h.call('read', { query: path });
    assert.match(body.content[0].text, /media\/1\.wav/);
    assert.doesNotMatch(body.content[0].text, /media\/index\.txt/u);
    const list = await h.call('read', { query: root + 'media/index.txt' });
    assert.equal(list.isError, false, JSON.stringify(list.error));
    const text = list.content[0].text;
    assert.doesNotMatch(text, /orphan|external|example\.org|\.mp4/);
    assert.equal(text.match(/media\/1\.wav/gu)?.length, 1);
    if (ext === 'pptx') assert.match(text, /Slides 1, 2/);
    const route = text.match(/(?:slides\/\d+\/)?media\/1\.wav/u)[0];
    const file_path = root + route;
    assert.deepEqual(validFileExtensions('original', ext, route), ['.wav']);
    const leaf = await h.call('read', { query: file_path });
    assert.match(leaf.content[0].text, /46 bytes/);
    const exported = await h.call('export', { query: file_path, format: 'original', output: ext + '.wav' });
    assert.equal(exported.isError, false, JSON.stringify(exported.error));
    assert.deepEqual(await readFile(exported.value.file.path), wave());
    for (const bad of [file_path.replace('.wav', '.mp4'), file_path.replace('/media/1.', '/media/2.')]) {
      const badResult = await h.call('export', { query: bad, format: 'original' });
      assert.equal(badResult.isError, true);
    }
    const whole = await h.call('export', { query: root, format: 'original', output: 'copy.' + ext });
    assert.deepEqual(await readFile(whole.value.file.path), file);
  }
});

test('media occurrences, literal search, handles and the catalog use a shared human label', async t => {
  const h = await hostHarness(t);
  const shape = `<p:sp><p:nvSpPr><p:cNvPr id="42" name="Conversation [1]"/><p:cNvSpPr/><p:nvPr>
    <a:audioFile xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:link="audio"/>
    </p:nvPr></p:nvSpPr><p:spPr/></p:sp>`;
  await writeFile(join(h.directory, 'named.pptx'), slidesWithMedia(wave(), shape));
  for (const [query, searching] of [['named.pptx', false], ["named.pptx | rg -Fi 'Conversation [1]'", true],
    ['docio://named.pptx/versions/1/media/index.txt', false],
    ['docio://named.pptx/versions/1/slides/1/media/1.wav', false]]) {
    const result = await h.call('read', { query });
    const text = result.content[0].text;
    assert.match(text, /"Conversation \[1\]"/u);
    assert.doesNotMatch(text, /audio1\.wav|#42/u);
    if (searching) assert.match(text, /slides\/1\/media\/1\.wav/);
  }
});

test('media handles bind to a known revision, reject malformed streams and leave the destination unused', async t => {
  const h = await hostHarness(t);
  const file_path = 'sound.pptx';
  const path = join(h.directory, file_path);
  await writeFile(path, slidesWithMedia());
  const slide = await h.call('read', { query: file_path + ' | pages 2' });
  assert.match(slide.content[0].text, /slides\/2\/media\/1\.wav/);
  const select = version => 'docio://sound.pptx/versions/' + version + '/slides/2/media/1.wav';
  assert.throws(() => parseResourceUri(select(1).replace('.wav', '.exe')));
  await writeFile(path, slidesWithMedia(Buffer.from('file with wrong signature')));
  const damaged = await h.call('read', { query: file_path + ' | pages 2' });
  assert.match(damaged.content[0].text, /audio · invalid container/u);
  assert.doesNotMatch(damaged.content[0].text, /media\/1\.wav/);
  const failed = await h.call('export', { query: select(2), format: 'original', output: 'bad.wav' });
  assert.equal(failed.isError, true);
  assert.match(failed.content[0].text, /container/);
  await assert.rejects(stat(join(h.directory, 'bad.wav')), { code: 'ENOENT' });
  const previous = await h.call('export', { query: select(1), format: 'original', output: 'old.wav' });
  assert.equal(previous.isError, false, JSON.stringify(previous.error));
  assert.deepEqual(await readFile(previous.value.file.path), wave());
});

test('bounded media probes cross split ID3 and RIFF headers and stop before a large payload', async () => {
  const tag = Buffer.alloc(131072);
  const header = Buffer.from([0x49, 0x44, 0x33, 3, 0, 0, 0, 8, 0, 0]);
  const first = Buffer.from([0xff, 0xfb, 0x90, 0x64]);
  const mp3 = Buffer.concat([header, tag, first, Buffer.alloc(500000)]);
  let read = 0;
  async function* chunks(data) {
    for (let p = 0; p < data.length;) {
      const chunk = data.subarray(p, p + (p < 12 ? 3 : 8192));
      p += chunk.length;
      read = p;
      yield chunk;
    }
  }
  const check = (content, extension) => mediaHeaderMatches(chunks(content), { bytes: content.length, extension });
  assert.ok(await check(mp3, 'mp3'));
  assert.ok(matchesMediaContainer(mp3, 'mp3'));
  assert.ok(read < mp3.length / 2);
  assert.equal(await check(mp3.subarray(0, tag.length), 'mp3'), false);
  const pcm = Buffer.concat([wave(), Buffer.alloc(1000000)]);
  pcm.writeUInt32LE(pcm.length - 8, 4);
  assert.ok(await check(pcm, 'wav'));
  assert.ok(read < pcm.length / 10);
  pcm.writeUInt32LE(pcm.length, 4);
  assert.equal(await check(pcm, 'wav'), false);
});
