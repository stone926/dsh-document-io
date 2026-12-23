import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import test from 'node:test';
import { runInNewContext } from 'node:vm';
import { createClient } from '../dist/client/index.js';
import { readCardWindow } from '../dist/presentation/read-card.js';

const groups = [
  { part: { kind: 'page', index: 1 }, totalLines: 5, lines: [{ number: 1, text: '[page 1]', marker: 'page' }, { number: 4, text: 'a' }] },
  { part: { kind: 'page', index: 3 }, totalLines: 3, lines: [] },
  { part: { kind: 'page', index: 4 }, totalLines: 7, lines: [{ number: 2, text: 'b' }] },
];

test('the read card preserves gaps and distinguishes pages and ranges with independent line numbers', () => {
  assert.deepEqual(readCardWindow(groups), {
    offset: 1, totalLines: 15,
    lines: [{ number: 1, text: '[page 1]' }, { number: 4, text: 'a' }, { number: 10, text: '[page 4] b' }],
  });
  assert.deepEqual(readCardWindow([groups[2]]), { offset: 2, totalLines: 7, lines: groups[2].lines });
  assert.deepEqual(readCardWindow([groups[1]]), { offset: 1, totalLines: 3, lines: [] });
  const ranges = ['A1:A2', 'D3:D4'].map(range => ({
    lines: [{ number: 1, text: 'data' }], totalLines: 2, part: { kind: 'sheet', index: 1, label: 'Sales', range },
  }));
  assert.deepEqual(readCardWindow(ranges).lines, [
    { number: 1, text: '[Sales!A1:A2] data' }, { number: 3, text: '[Sales!D3:D4] data' },
  ]);
});

const react = { createElement: (component, props) => component(props) };
const read = { options: { key: 'read' }, locale: 'conversation', inject: () => ({}), component: props => props.block };
const image = {
  options: { key: 'read_image' },
  component: ({ block, renderSlot, loadImage }) => {
    assert.equal(block.call.name, 'read_image');
    return renderSlot('tool.call.images', { images: block.content.filter(item => item.type === 'image'), loadImage });
  },
};

function mount(client, rows = [read, image]) {
  let row;
  client.apply({ slots: {
    inject: (key, run) => { if (key === 'tool.call.images') run(); },
    entriesOfSlot: key => { assert.equal(key, 'tool.call.toolview'); return rows; },
    register(options, component) {
      assert.equal(options.key, 'read');
      assert.equal(options.inject, read.inject);
      assert.equal(options.locale, read.locale);
      assert.ok(options.priority < 0);
      row = component;
      return () => { row = undefined; };
    },
  } });
  return row;
}

test('DSH Web bundle forwards ordered single and multi-image read results to the native gallery without changing the call', async () => {
  const pkg = JSON.parse(await readFile(new URL('../package.json', import.meta.url)));
  assert.equal(pkg.dsh.client.platform, 'web');
  const script = await readFile(new URL('../' + pkg.exports['./client'], import.meta.url), 'utf8');
  let client;
  runInNewContext(script, { window: { __ModuleLoader__: {
    load({ id, factory }) {
      assert.equal(id, pkg.name);
      client = factory(name => { assert.equal(name, 'react'); return react; });
    },
  } } });
  const row = mount(client);
  for (const count of [1, 2]) {
    const images = Array.from({ length: count }, (_, index) => ({ type: 'image', attachment: { attachmentId: String(index) } }));
    const content = images.flatMap(item => [{ type: 'text', text: 'page' }, item]);
    const block = Object.freeze({ kind: 'tool-result', call: Object.freeze({ name: 'read' }), content, isError: false });
    const loadImage = () => {};
    const owner = row({ block, loadImage, renderFactorySlot(key, input) {
      assert.equal(key, 'conversation.images.content');
      return input;
    } });
    assert.equal(owner.loadImage, loadImage);
    assert.deepEqual(owner.images, images);
    assert.equal(block.call.name, 'read');
  }
});

test('native text, errors and running calls pass through and grouped session metadata replays without mutation', () => {
  const client = createClient(react);
  assert.equal(mount(client, [read]), undefined);
  const row = mount(client);
  const result = { kind: 'tool-result', call: { name: 'read' }, content: [{ type: 'text', text: 'body' }] };
  const grouped = { ...result, meta: { path: 'demo.pdf', docio: { kind: 'docio-view', groups } } };
  const replay = row({ block: grouped });
  assert.equal(grouped.meta.lines, undefined);
  assert.deepEqual(replay.meta.lines, readCardWindow(groups).lines);
  for (const block of [result, replay, { phase: 'start' }, { ...result, isError: true, content: [{ type: 'image' }] },
    { ...result, meta: { docio: { kind: 'docio-view', groups: [null] } } }]) {
    assert.equal(row({ block }), block);
  }
});
