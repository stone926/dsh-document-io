import json
from hashlib import sha256
from os import getenv
from pathlib import Path

CORPUS = Path(getenv("DSH_DOCUMENT_CORPUS") or Path(__file__).resolve().parents[2] / ".local" / "docs_dataset")


def corpus_evidence(variable):
    filename = getenv(variable)
    if filename and Path(filename).is_file():
        return json.loads(Path(filename).read_text(encoding="utf-8"))
    return None


def corpus_document(kind, size, digest):
    directory = CORPUS / kind
    if not directory.is_dir():
        return None
    for candidate in sorted(directory.iterdir()):
        if not candidate.is_file() or candidate.stat().st_size != size:
            continue
        if sha256(candidate.read_bytes()).hexdigest() == digest:
            return candidate
    return None
