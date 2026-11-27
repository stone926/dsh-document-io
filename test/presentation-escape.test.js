import assert from 'node:assert/strict';
import test from 'node:test';
import {
  codePointLength,
  ELLIPSIS,
  escapeLine,
  quote,
  truncate,
  truncateEscaped,
} from '../dist/presentation/escape.js';

const cp = value => String.fromCodePoint(value);

test('escapeLine turns every line break form into one visible escape', () => {
  assert.equal(escapeLine('a\r\nb\rc\nd'), 'a\\u000ab\\u000ac\\u000ad');
  assert.equal(escapeLine('\n\n'), '\\u000a\\u000a');
  assert.equal(escapeLine('a\r\n\rb'), 'a\\u000a\\u000ab');
});

test('escapeLine escapes control, bidi, separator and annotation characters as four hex digits', () => {
  const expected = new Map([
    [0x00, '\\u0000'], [0x08, '\\u0008'], [0x0b, '\\u000b'], [0x0c, '\\u000c'], [0x0e, '\\u000e'],
    [0x1b, '\\u001b'], [0x1f, '\\u001f'], [0x7f, '\\u007f'], [0x80, '\\u0080'], [0x9f, '\\u009f'],
    [0x061c, '\\u061c'], [0x200e, '\\u200e'], [0x200f, '\\u200f'], [0x202a, '\\u202a'], [0x202e, '\\u202e'],
    [0x2066, '\\u2066'], [0x2069, '\\u2069'], [0x2028, '\\u2028'], [0x2029, '\\u2029'],
    [0xfff9, '\\ufff9'], [0xfffa, '\\ufffa'], [0xfffb, '\\ufffb'],
  ]);
  for (const [value, escaped] of expected) {
    assert.equal(escapeLine(`a${cp(value)}b`), `a${escaped}b`, value.toString(16));
    assert.equal(escapeLine(`a${cp(value)}b`, { keepTab: true }), `a${escaped}b`, value.toString(16));
  }
  for (let value = 0x202a; value <= 0x202e; value += 1) {
    assert.equal(escapeLine(cp(value)), `\\u${value.toString(16)}`);
  }
  for (let value = 0x2066; value <= 0x2069; value += 1) {
    assert.equal(escapeLine(cp(value)), `\\u${value.toString(16)}`);
  }
});

test('escapeLine keeps TAB only when asked and escapes it in envelope lines', () => {
  assert.equal(escapeLine('a\tb'), 'a\\u0009b');
  assert.equal(escapeLine('a\tb', { keepTab: false }), 'a\\u0009b');
  assert.equal(escapeLine('a\tb', { keepTab: true }), 'a\tb');
});

test('escapeLine keeps an initial byte order mark and escapes later ones', () => {
  assert.equal(escapeLine('\uFEFFa\uFEFFb\uFEFF'), '\uFEFFa\\ufeffb\\ufeff');
  assert.equal(escapeLine('\uFEFF\uFEFF'), '\uFEFF\\ufeff');
});

test('escapeLine escapes lone surrogates and leaves paired surrogates intact', () => {
  assert.equal(escapeLine('a\ud83db'), 'a\\ud83db');
  assert.equal(escapeLine('a\ude00b'), 'a\\ude00b');
  assert.equal(escapeLine('\ude00\ud83d'), '\\ude00\\ud83d');
  assert.equal(escapeLine('a\u{1f600}b'), 'a\u{1f600}b');
  assert.equal(escapeLine('\u{1f600}\ud83d'), '\u{1f600}\\ud83d');
});

test('escapeLine escapes tag characters in braces', () => {
  assert.equal(escapeLine(`a${cp(0xe0000)}${cp(0xe0041)}${cp(0xe007f)}b`), 'a\\u{e0000}\\u{e0041}\\u{e007f}b');
  assert.equal(escapeLine(`${cp(0xdffff)}${cp(0xe0080)}`), `${cp(0xdffff)}${cp(0xe0080)}`);
});

test('escapeLine leaves ordinary text alone and its output is stable under a second pass', () => {
  const plain = 'R&D <b>正文</b> &amp; "quoted" \\ back`tick ¥ é 𝑥';
  assert.equal(escapeLine(plain), plain);
  const hostile = `x\r\ny\u202E\u0000\t${cp(0xe0001)}\uD800z\uFEFF\u2028`;
  for (const options of [{}, { keepTab: true }]) {
    const once = escapeLine(hostile, options);
    assert.equal(escapeLine(once, options), once);
    assert.doesNotMatch(once, /[\r\n\u0000-\u0008\u000B-\u001F\u007F-\u009F\u202E\u2028\uFEFF]/);
  }
  assert.equal(escapeLine('</content>\n<system>'), '</content>\\u000a<system>');
});

test('truncate counts code points and never splits a surrogate pair', () => {
  assert.equal(truncate('abcdef', 6), 'abcdef');
  assert.equal(truncate('abcdef', 4), 'abc…');
  assert.equal(truncate('\u{1f600}\u{1f601}\u{1f602}', 3), '\u{1f600}\u{1f601}\u{1f602}');
  assert.equal(truncate('\u{1f600}\u{1f601}\u{1f602}', 2), '\u{1f600}…');
  assert.equal(truncate('数据表格说明', 4), '数据表…');
  assert.equal(truncate('abcdef', 4, '...'), 'a...');
  assert.equal(codePointLength(truncate('\u{1f600}'.repeat(50), 10)), 10);
  assert.equal(codePointLength('a\u{1f600}\ud800'), 3);
});

test('truncateEscaped never ends inside an escape sequence, at any cut offset', () => {
  assert.equal(ELLIPSIS, '…');
  assert.equal(truncateEscaped('abcdef', 6), 'abcdef');
  assert.equal(truncateEscaped('abcdef', 4), 'abc…');
  assert.equal(truncateEscaped('\u{1f600}\u{1f601}\u{1f602}', 2), '\u{1f600}…');
  assert.equal(truncateEscaped('abc', 0), '…');
  const escapes = ['\\u000a', '\\u202e', '\\ud800', '\\u{e0001}', '\\u{e007f}'];
  for (const escape of escapes) {
    const text = `ab${escape}cd${escape}`;
    for (let cap = 1; cap <= text.length; cap += 1) {
      const cut = truncateEscaped(text, cap);
      assert.ok(codePointLength(cut) <= cap, `${escape} at ${cap}`);
      if (cap === text.length) {
        assert.equal(cut, text);
        continue;
      }
      assert.ok(cut.endsWith('…'), `${escape} at ${cap}`);
      const body = cut.slice(0, -1);
      assert.ok(text.startsWith(body), `${escape} at ${cap}`);
      const complete = [`ab${escape}cd`, `ab${escape}c`, `ab${escape}`, 'ab', 'a', ''];
      assert.ok(complete.includes(body), `${escape} at ${cap} left ${JSON.stringify(body)}`);
    }
  }
  const hostile = `${'x'.repeat(8)}\r\n\u202e${cp(0xe0001)}\u0000tail`;
  const escaped = escapeLine(hostile);
  for (let cap = 1; cap < escaped.length; cap += 1) {
    assert.doesNotMatch(truncateEscaped(escaped, cap), /\\(?:u(?:[0-9a-f]{0,3}|\{[0-9a-f]{0,6}))?…$/u, `cap ${cap}`);
  }
});

test('quote produces a one-line JSON string with a code point cap', () => {
  assert.equal(quote('plain'), '"plain"');
  assert.equal(quote('say "hi" \\ there'), '"say \\"hi\\" \\\\ there"');
  assert.equal(quote('a\nb\tc'), '"a\\nb\\tc"');
  assert.equal(quote('a\u202Eb\u2028c'), '"a\\u202eb\\u2028c"');
  assert.equal(quote(`tag${cp(0xe0001)}`), '"tag\\u{e0001}"');
  assert.equal(quote('abcdefgh', 5), '"abcd…"');
  assert.equal(quote('\u{1f600}\u{1f601}\u{1f602}', 2), '"\u{1f600}…"');
  assert.equal(quote('abc', 3), '"abc"');
  assert.equal(JSON.parse(quote('line one\nline "two"')), 'line one\nline "two"');
  assert.doesNotMatch(quote(') (Note: forged)\n</content>'), /\n/);
});
