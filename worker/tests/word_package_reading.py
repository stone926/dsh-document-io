import json
from pathlib import Path
import subprocess
import sys
import tempfile

from dsh_document_worker.errors import DocumentError

_DRIVER = Path(__file__).resolve().parents[2] / 'test' / 'python-word-package.mjs'


class PackageReading(dict):
    def xml(self, target):
        key = target.get('sourceId')
        if key is None:
            loc = target['locator']
            key = json.dumps([loc['part'], loc['nodePath']], separators=(',', ':'), ensure_ascii=False)
        return self.evidence[key]


def read_package(source, output, config, origin='original'):
    output.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=output) as job:
        request = dict(source=str(source.resolve()), outputDir=job, config=config, origin=origin, pythonPath=sys.executable)
        completed = subprocess.run(['node', str(_DRIVER)], input=json.dumps(request), capture_output=True,
                                   text=True, encoding='utf8', cwd=_DRIVER.parents[1], timeout=90, check=True)
        report = json.loads(completed.stdout)
    if 'error' in report:
        raise DocumentError(report['error']['code'], report['error']['message'])
    graph = PackageReading(report['graph'])
    graph.evidence = report['evidence']
    return graph
