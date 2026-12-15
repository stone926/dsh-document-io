import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { toHostError } from '../dist/host/errors.js';
import { WordResources } from '../dist/word/word-resources.js';

function shortHash(value) {
  return createHash('sha256').update(value).digest('hex').slice(0, 12);
}

test('Word source version changes report safe checkpoint diagnostics and remain retryable', async () => {
  const expectedVersion = 'opaque-provider-revision-one';
  const observedVersion = 'opaque-provider-revision-two';
  const resources = new WordResources({});
  const bound = {
    args: {},
    source: {
      version: expectedVersion,
      size: 4096,
      async stat() { return { version: observedVersion, size: 4096, kind: 'file' }; },
    },
  };

  await assert.rejects(resources.current(bound, 'projection-publish'), error => {
    assert.equal(error.code, 'DOCUMENT_SOURCE_CHANGED');
    assert.equal(error.stage, 'inspect');
    assert.equal(error.reason, 'source-changed');
    assert.equal(error.retryable, true);
    assert.equal(error.details.retryClass, 'changed-request');
    assert.equal(error.details.diagnostic, 'word-source-version-mismatch');
    assert.equal(error.details.checkpoint, 'projection-publish');
    assert.equal(error.details.versionEqual, false);
    assert.equal(error.details.expectedVersionHash, shortHash(expectedVersion));
    assert.equal(error.details.observedVersionHash, shortHash(observedVersion));
    assert.equal(error.details.expectedSize, 4096);
    assert.equal(error.details.observedSize, 4096);
    assert.equal(error.details.sizeEqual, true);
    assert.match(error.message, /checkpoint=projection-publish; version_equal=false/);
    assert.match(error.message, /expected_size=4096; observed_size=4096/);
    assert.doesNotMatch(error.message, new RegExp(expectedVersion));
    assert.doesNotMatch(error.message, new RegExp(observedVersion));
    const hostError = toHostError(error);
    assert.equal(hostError.stage, 'inspect');
    assert.equal(hostError.retryable, true);
    assert.equal(hostError.diagnosticDTO.retryClass, 'changed-request');
    assert.equal(hostError.diagnostic, 'word-source-version-mismatch');
    assert.equal(hostError.diagnosticDTO.diagnostic, 'word-source-version-mismatch');
    assert.doesNotMatch(hostError.message, /diagnostic:|word-source-version-mismatch|retryable/);
    assert.match(hostError.message, /version_equal=false/);
    return true;
  });
});

test('Word source disappearance keeps the guard and reports unavailable observations', async () => {
  const expectedVersion = 'opaque-provider-revision';
  const resources = new WordResources({});
  const bound = {
    args: {},
    source: {
      version: expectedVersion,
      size: 128,
      async stat() { return null; },
    },
  };

  await assert.rejects(resources.current(bound, 'window-return'), error => {
    assert.equal(error.code, 'DOCUMENT_SOURCE_CHANGED');
    assert.equal(error.retryable, true);
    assert.equal(error.details.retryClass, 'changed-request');
    assert.equal(error.details.checkpoint, 'window-return');
    assert.equal(error.details.versionEqual, false);
    assert.equal(error.details.expectedVersionHash, shortHash(expectedVersion));
    assert.equal(error.details.observedVersionHash, null);
    assert.equal(error.details.expectedSize, 128);
    assert.equal(error.details.observedSize, null);
    assert.equal(error.details.sizeEqual, null);
    assert.match(error.message, /observed_version_hash=unknown/);
    assert.doesNotMatch(error.message, new RegExp(expectedVersion));
    return true;
  });
});
