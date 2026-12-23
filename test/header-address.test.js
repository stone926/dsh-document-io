import assert from 'node:assert/strict';
import test from 'node:test';
import { baseHeader } from '../dist/presentation/header.js';
import { deliveredView } from '../dist/presentation/view-address.js';
import { resourceUri } from '../dist/resource-uri.js';

const root = resourceUri('fixture.pdf', '', 1);
const source = (displayPath, format) => ({ displayPath, format, mount: 'fixture.pdf', locationKind: 'page', version: 1, versionRoot: root });

test('the base header names the format only for untrusted suffixes or derived readings', () => {
  // Suffix names the format: the word would only repeat the extension.
  assert.equal(baseHeader(source('fixture.pdf', 'pdf')), `(Base ${root})`);
  assert.equal(baseHeader(source('fixture.pdf', 'pdf'), 'pages/2'), `(Base ${root} · pages/2)`);
  assert.equal(baseHeader(source('fixture.pdf', 'pdf'), 'pages/2', ['2 pages']), `(Base ${root} · pages/2 · 2 pages)`);
  // Suffix missing or naming another format: the detection result is the fact.
  assert.equal(baseHeader(source('fixture.pptx', 'docx')), `(Base ${root} · docx)`);
  assert.equal(baseHeader(source('fixture', 'pdf')), `(Base ${root} · pdf)`);
  assert.equal(baseHeader(source('fixture.txt', 'pdf'), 'pages/2'), `(Base ${root} · pdf pages/2)`);
  // Derived readings: conversion, recalculation and the version list.
  assert.equal(baseHeader(source('fixture.pdf', 'pdf'), undefined, [], { quality: 'not-verified', converted: 'docx' }),
    `(Base ${root} · pdf)`);
  assert.equal(baseHeader(source('fixture.pdf', 'pdf'), undefined, [], { quality: 'not-verified', recalculated: true }),
    `(Base ${root} · pdf)`);
  assert.equal(baseHeader(source('fixture.pdf', 'pdf'), 'versions'), '(Base docio://fixture.pdf · pdf versions)');
});

test('delivered view headers keep the leaf address and the reading kind across formats', () => {
  const line = tail => deliveredView(`(Base ${root}${tail ? ' · ' + tail : ''})\n1: row`);
  assert.deepEqual(line(undefined), { mount: 'fixture.pdf', version: 1, body: true, grouped: false, route: 'reading.txt', root: true });
  // The address survives with or without the format word, and fields never stand in for it.
  assert.equal(line('pdf pages/2')?.route, 'pages/2/reading.txt');
  assert.equal(line('pages/2')?.route, 'pages/2/reading.txt');
  assert.equal(line('pdf')?.route, 'reading.txt');
  assert.equal(line('2 pages')?.route, 'reading.txt');
  assert.equal(line('2 pages · literal')?.route, 'reading.txt');
  assert.equal(line('sheets/2 "name" [hidden]')?.route, 'sheets/2/reading.txt');
  assert.equal(line('pdf versions')?.route, 'versions');
  assert.equal(line('pdf selection')?.grouped, true);
  assert.equal(line('selection')?.grouped, true);
  // A path-like foreign leaf is never mistaken for the current reading.
  assert.equal(line('E:\\dir\\f.docx'), undefined);
  // Navigation views keep `body: false` with or without their query marker.
  for (const tail of ['literal', 'literal (normalized)', 'literal in value', 'regex (normalized) in value',
    'outline', 'search "legacy"', '2 pages · outline']) {
    assert.equal(line(tail)?.body, false, tail);
  }
  for (const tail of [undefined, '2 pages', 'pdf pages/2', 'recalculated', 'via DOCX']) {
    assert.equal(line(tail)?.body, true, String(tail));
  }
});
