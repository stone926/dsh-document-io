import json
from hashlib import sha256

import pytest

from dsh_document_worker.__main__ import dispatch


@pytest.mark.parametrize('status', ['prepared', 'unavailable', 'not-needed'])
def test_preparation_protocol_only_returns_prepared_hash_for_a_copy(tmp_path, monkeypatch, status):
    from dsh_document_worker import word_binary_bookmarks, word_protocol

    source = tmp_path / 'source.doc'
    source.write_bytes(b'original DOC')
    source_hash = sha256(source.read_bytes()).hexdigest()
    prepared_hash = sha256(b'prepared DOC').hexdigest()
    changed = status == 'prepared'
    metadata = dict(schema='doc-field-bookmarks-v1', status=status, changed=changed,
                    originalSha256=source_hash, preparedSha256=prepared_hash if changed else None)
    monkeypatch.setattr(word_protocol, 'legacy_inventory', lambda *_: dict(originalSha256=source_hash))

    def prepare(_source, output, *_args, **_kwargs):
        if changed:
            output.write_bytes(b'prepared DOC')
        return metadata

    monkeypatch.setattr(word_binary_bookmarks, 'prepare_field_bookmarks', prepare)
    output = tmp_path / 'output'
    result = dispatch(object(), dict(protocolVersion=3, op='word_prepare_doc', format='doc',
                      source=str(source), outputDir=str(output)), tmp_path)
    assert result['sourceSha256'] == source_hash
    assert result['modified'] is changed
    assert json.loads((output / result['artifacts']['preparation']).read_text(encoding='utf8')) == metadata
    if changed:
        assert result['preparedSha256'] == prepared_hash
        assert (output / result['artifacts']['source']).read_bytes() == b'prepared DOC'
    else:
        assert 'preparedSha256' not in result
        assert 'source' not in result['artifacts']
        assert not (output / 'prepared.doc').exists()
