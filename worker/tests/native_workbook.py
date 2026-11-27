import json
from pathlib import Path
import subprocess

from dsh_document_worker.errors import DocumentError

DRIVER = Path(__file__).resolve().parents[2] / "test" / "xlsx-fixture-reader.mjs"


def run(op, **args):
    result = subprocess.run(["node", str(DRIVER)], input=json.dumps(dict(op=op, **args)), encoding="utf-8",
                            capture_output=True, check=True, timeout=30)
    data = json.loads(result.stdout)
    if "error" in data:
        error = data["error"]
        raise DocumentError(error.get("code"), error["message"], reason=error.get("reason"))
    return data["value"]


def build(source, config, selection=None, origin="source-file"):
    return run("build", source=str(source), config=config, selection=selection or {}, origin=origin)
