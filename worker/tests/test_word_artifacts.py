import json
from pathlib import Path
from dsh_document_worker.word_artifacts import write_graph
from dsh_document_worker.word_protocol import publish
from dsh_document_worker.errors import DocumentError
import hashlib,pytest


def test_streamed_graph_matches_json_bytes_and_retains_committed_file_on_budget_failure(tmp_path):
    graph={'schemaVersion':'word-graph-v1','objects':[], 'stories':[], 'representations':[], 'issues':[], 'metadata':['汉字😀\\\"'*50000,{'x':1}]}
    path=tmp_path/'word-graph.json'
    expected=json.dumps(graph,ensure_ascii=False,separators=(',',':')).encode()
    info=write_graph(graph,path,{'maxArtifactBytes':len(expected)})
    assert path.read_bytes()==expected
    assert info=={'bytes':len(expected),'sha256':hashlib.sha256(expected).hexdigest()}
    with pytest.raises(DocumentError):write_graph(graph,path,{'maxArtifactBytes':len(expected)-1})
    assert path.read_bytes()==expected
    assert not path.with_name(path.name+'.partial').exists()


def test_protocol_publishes_binary_graph_with_verified_file_manifest(tmp_path):
    graph={'schemaVersion':'word-graph-v1','objects':[], 'stories':[], 'representations':[], 'issues':[], 'custom':{'sourceXml':'<w:p xmlns:w="urn:word">'+('body'*3000)+'</w:p>'}}
    publish(graph,tmp_path,{'maxArtifactBytes':1024*1024})
    wire=json.loads((tmp_path/'word-graph.json').read_text())
    assert wire == graph
    manifest=json.loads((tmp_path/'manifest.json').read_text())
    for item in manifest['files']:
        data=(tmp_path/item['path']).read_bytes()
        assert len(data)==item['bytes']
        assert hashlib.sha256(data).hexdigest()==item['sha256']
