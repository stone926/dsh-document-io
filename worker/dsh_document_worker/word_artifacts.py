import hashlib
import json
from pathlib import Path
from .errors import DocumentError


def _graph_chunks(graph):
    dumps = lambda item: json.dumps(item, ensure_ascii=False, separators=(',', ':'))
    yield '{'
    for index, (key, item) in enumerate(graph.items()):
        if index:
            yield ','
        yield dumps(key) + ':'
        if isinstance(item, list):
            yield '['
            for position, row in enumerate(item):
                if position:
                    yield ','
                yield dumps(row)
            yield ']'
        else:
            yield dumps(item)
    yield '}'


def write_graph(graph, path, config):
    path = Path(path)
    temporary = path.with_name(path.name + '.partial')
    limit = config.get('maxArtifactBytes', 256 * 1024**2)
    size = 0
    digest = hashlib.sha256()
    pending = bytearray()
    try:
        with temporary.open('wb') as stream:
            for token in _graph_chunks(graph):
                for offset in range(0, len(token), 16384):
                    data = token[offset:offset + 16384].encode('utf8')
                    size += len(data)
                    if size > limit:
                        raise DocumentError('DOCUMENT_TOO_LARGE', 'Word graph exceeds its artifact budget.')
                    pending.extend(data)
                    if len(pending) >= 65536:
                        digest.update(pending)
                        stream.write(pending)
                        pending.clear()
            if pending:
                digest.update(pending)
                stream.write(pending)
        temporary.replace(path)
    finally:
        temporary.unlink(missing_ok=True)
    return dict(bytes=size, sha256=digest.hexdigest())
