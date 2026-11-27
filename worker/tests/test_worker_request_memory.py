import json
import os
from pathlib import Path
import subprocess
import sys

import pytest

from dsh_document_worker import __main__ as worker


@pytest.mark.parametrize('op', ['word_math', 'word_image', 'word_binary', 'word_prepare_doc', 'word_legacy'])
def test_successful_word_request_runs_full_collection(monkeypatch, op):
    calls = []
    monkeypatch.setattr(worker.gc, 'collect', lambda: calls.append(True))
    response = dict(ok=True, result={'artifact': 'unchanged'})
    worker._release_request_memory({'op': op}, response)
    assert calls == [True]
    assert response == dict(ok=True, result={'artifact': 'unchanged'})


@pytest.mark.parametrize('frame,response', [
    ({'op': 'word_math'}, {'ok': False}),
    ({'op': 'word_image'}, {'ok': None}),
    ({'op': 'inspect'}, {'ok': True}),
    ({'op': 'health'}, {'ok': True}),
    (None, {'ok': False}),
])
def test_lightweight_or_failed_requests_do_not_collect(monkeypatch, frame, response):
    monkeypatch.setattr(worker.gc, 'collect', lambda: pytest.fail('unexpected collection'))
    worker._release_request_memory(frame, response)


def test_collection_failure_preserves_completed_response(monkeypatch):
    def failed_collection():
        raise RuntimeError('collection unavailable')
    monkeypatch.setattr(worker.gc, 'collect', failed_collection)
    response = dict(ok=True, result={'artifact': 'unchanged'})
    worker._release_request_memory({'op': 'word_math'}, response)
    assert response == dict(ok=True, result={'artifact': 'unchanged'})


@pytest.mark.parametrize('op,fail,expected_alive', [
    ('word_math', False, False),
    ('word_image', False, False),
    ('word_math', True, True),
    ('inspect', False, True),
])
def test_protocol_releases_cycles_before_processing_next_frame(tmp_path, op, fail, expected_alive):
    script = '''
import gc, weakref
from dsh_document_worker import __main__ as worker
from dsh_document_worker.errors import DocumentError
gc.disable()
references = []
class Payload:
    def __init__(self):
        self.cycle = self
        self.bytes = bytearray(1024 * 1024)
def dispatch(backend, request, root):
    if request['op'] == 'health':
        return {'alive': references[-1]() is not None}
    payload = Payload()
    references.append(weakref.ref(payload))
    if request.get('fail'):
        raise DocumentError('DOCUMENT_CORRUPT', 'Expected fixture error.')
    return {'artifact': 'unchanged'}
worker.dispatch = dispatch
raise SystemExit(worker.main())
'''
    frames = [dict(protocolVersion=3, id='work', op=op, fail=fail),
              dict(protocolVersion=3, id='next', op='health')]
    env = dict(os.environ, DSH_DOCUMENT_WORKER_ROOT=str(tmp_path),
               PYTHONPATH=str(Path(worker.__file__).resolve().parents[1]))
    completed = subprocess.run([sys.executable, '-c', script], input=''.join(json.dumps(frame) + '\n' for frame in frames),
                               text=True, encoding='utf-8', capture_output=True, env=env, timeout=30)
    assert completed.returncode == 0, completed.stderr
    responses = [json.loads(line) for line in completed.stdout.splitlines()]
    assert len(responses) == 2
    assert responses[0]['id'] == 'work'
    assert responses[0]['ok'] is not fail
    if not fail:
        assert responses[0]['result'] == {'artifact': 'unchanged'}
    assert responses[1] == dict(protocolVersion=3, id='next', ok=True, result={'alive': expected_alive})
