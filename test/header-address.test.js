import assert from 'node:assert/strict';
import test from 'node:test';
import { baseHeader } from '../dist/presentation/header.js';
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
