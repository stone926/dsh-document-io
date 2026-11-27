import gc
import json
import logging
import os
from pathlib import Path
import socket
import sys
from . import (
    DEFAULT_MAX_ARTIFACT_BYTES, DEFAULT_MAX_IMAGE_BYTES, DEFAULT_MAX_SLIDES, DEFAULT_MAX_VIEW_BYTES,
    PROTOCOL_VERSION,
)
from .backend import Backend
from .errors import DocumentError
from .exhaustion import memory_exhausted
from .validation import controlled_path, positive_int

MAX_FRAME = 65536


def deny_network(*args, **kwargs):
    raise OSError("Document worker runtime network is disabled.")


def enable_offline():
    socket.create_connection = deny_network
    socket.socket.connect = deny_network
    socket.socket.connect_ex = deny_network
    socket.socket.sendto = deny_network
    socket.getaddrinfo = deny_network
    socket.gethostbyname = deny_network
    socket.gethostbyname_ex = deny_network
    socket.getnameinfo = deny_network


def dispatch(backend, request, root):
    if request.get("protocolVersion") != PROTOCOL_VERSION:
        raise DocumentError("DOCUMENT_PROTOCOL_ERROR", "Unsupported private worker protocol.", "ipc")
    config = request.get("config") or {}
    if not isinstance(config, dict):
        raise DocumentError("DOCUMENT_INVALID_ARGUMENT", "Worker configuration must be an object.", "ipc")
    for key, default, maximum in (("maxInputBytes", 100 * 1024**2, 100 * 1024**2), ("maxDocumentPages", DEFAULT_MAX_SLIDES, 5000),
                                   ("maxImagePixels", 16_777_216, 67_108_864),
                                   ("maxImageBytes", DEFAULT_MAX_IMAGE_BYTES, 33_554_432), ("maxLineChars", 1200, 2000),
                                   ("maxImageDimension", 8192, 16384),
                                   ("parseTimeoutMs", 180000, 600000), ("officeRenderTimeoutMs", 120000, 600000),
                                   ("maxArtifactBytes", DEFAULT_MAX_ARTIFACT_BYTES, 512 * 1024**2),
                                   ("maxViewBytes", DEFAULT_MAX_VIEW_BYTES, DEFAULT_MAX_VIEW_BYTES)):
        config[key] = positive_int(config.get(key), key, default, maximum)
    if config["maxLineChars"] < 64:
        raise DocumentError("DOCUMENT_INVALID_ARGUMENT", "maxLineChars must be at least 64.")
    op = request.get("op")
    if op == "health":
        if request.get("format") in ("doc", "docx"):
            from .word_protocol import health
            return health()
        return backend.health(config)
    source = controlled_path(request.get("source"), root, exists=True)
    fmt = request.get("format")
    if fmt not in ("docx", "pptx", "xlsx", "doc", "xls", "ppt"):
        raise DocumentError("DOCUMENT_UNSUPPORTED_FORMAT", "Unsupported document format.")
    if op == "inspect":
        from .validation import inspect_source
        page_limit = request.get("pageLimit", True)
        if type(page_limit) is not bool:
            raise DocumentError("DOCUMENT_INVALID_ARGUMENT", "pageLimit must be a boolean.", "inspect")
        selection = request.get("selection")
        sheet = selection.get("sheet") if fmt == "xls" and isinstance(selection, dict) else None
        if sheet is not None and (not isinstance(sheet, str) or not sheet or len(sheet) > 31):
            raise DocumentError("DOCUMENT_INVALID_ARGUMENT", "Worksheet inspection requires an exact sheet name.", "inspect")
        return inspect_source(source, fmt, config, page_limit=page_limit, sheet=sheet)
    output = controlled_path(request.get("outputDir"), root)
    if output == source or output.is_relative_to(source):
        raise DocumentError("DOCUMENT_INVALID_ARGUMENT", "Artifact output must be separate from source.")
    if op == "prepare_legacy":
        from .legacy_container import prepare_legacy_container
        return prepare_legacy_container(source, output, fmt, config)
    if op == "prepare_slide_pdf" and fmt == "ppt":
        from .legacy_ppt import prepare_slide_pdf
        return prepare_slide_pdf(source, output, config)
    if op == "word_prepare_doc":
        from .word_protocol import legacy_inventory
        from .word_binary_bookmarks import prepare_field_bookmarks
        output.mkdir(parents=True, exist_ok=True)
        inventory = legacy_inventory(source, config)
        value = prepare_field_bookmarks(source, output / 'prepared.doc', inventory.get('fieldEvidence', {}).get('entries', []),
            config, expected_sha256=inventory['originalSha256'])
        (output / 'preparation.json').write_text(json.dumps(value, ensure_ascii=False), encoding='utf8')
        return dict(artifacts={'preparation':'preparation.json', **({'source':'prepared.doc'} if value['changed'] else {})},
            modified=value['changed'], sourceSha256=value['originalSha256'],
            **({'preparedSha256': value['preparedSha256']} if value['changed'] else {}))
    if op == "word_binary":
        from .word_binary import scan_binary
        from .word_protocol import legacy_inventory, publish
        legacy = legacy_inventory(source, config)
        graph = scan_binary(source, output, config, request.get('failure') or {},field_evidence=legacy.get('fieldEvidence'))
        graph['legacy'] = legacy
        return publish(graph, output, config)
    if op == "word_legacy":
        from .word_protocol import legacy_inventory
        output.mkdir(parents=True, exist_ok=True)
        value = legacy_inventory(source, config)
        (output / 'legacy.json').write_text(json.dumps(value, ensure_ascii=False), encoding='utf8')
        return dict(artifacts=dict(inventory='legacy.json'), sourceSha256=value['originalSha256'])
    if op == "word_math":
        from .word_jobs import run_math
        return run_math(source, output, config)
    if op == "word_image":
        from .word_jobs import render_image
        return render_image(source, output, config)
    if op == "parse":
        if request.get("page") is not None:
            raise DocumentError("DOCUMENT_INVALID_ARGUMENT", "Structural parsing reads the whole document.")
        return backend.parse(source, fmt, output, config, request.get("selection"), request.get("valueOrigin", "source-file"), request.get("parserFingerprint"))
    raise DocumentError("DOCUMENT_PROTOCOL_ERROR", "Unknown worker operation.", "ipc")


def _release_request_memory(request, response):
    if (not isinstance(request, dict) or response.get('ok') is not True
            or request.get('op') not in ('word_binary', 'word_prepare_doc', 'word_legacy', 'word_math', 'word_image')):
        return
    try:
        gc.collect()
    except Exception:
        pass


def main():
    raw_root = os.environ.get("DSH_DOCUMENT_WORKER_ROOT")
    if not raw_root or not Path(raw_root).is_absolute():
        sys.stderr.write("Document worker requires an absolute private root.\n")
        return 2
    root = Path(raw_root).resolve()
    root.mkdir(parents=True, exist_ok=True)
    enable_offline()
    logging.disable(logging.CRITICAL)
    backend = Backend()
    protocol = os.fdopen(os.dup(sys.stdout.fileno()), "w", encoding="utf-8", buffering=1)
    os.dup2(sys.stderr.fileno(), sys.stdout.fileno())
    while True:
        frame = sys.stdin.buffer.readline(MAX_FRAME + 1)
        if not frame:
            return 0
        request_id, request = None, None
        try:
            if len(frame) > MAX_FRAME or not frame.endswith(b"\n"):
                raise DocumentError("DOCUMENT_PROTOCOL_ERROR", "IPC frame exceeds the bounded request limit.", "ipc")
            request = json.loads(frame)
            if not isinstance(request, dict) or not isinstance(request.get("id"), (str, int)):
                raise DocumentError("DOCUMENT_PROTOCOL_ERROR", "IPC request requires an identifier.", "ipc")
            request_id = request["id"]
            result = dispatch(backend, request, root)
            response = dict(protocolVersion=PROTOCOL_VERSION, id=request_id, ok=True, result=result)
        except Exception as exc:
            if memory_exhausted(exc):
                backend.poisoned = True
                error = dict(code="DOCUMENT_TOO_LARGE", message="The document worker ran out of memory.",
                             stage="worker", reason="memory-exhausted", retryable=True)
            elif isinstance(exc, DocumentError):
                error = exc.as_dict()
            else:
                error = dict(code="DOCUMENT_OPERATION_FAILED", message=f"Worker operation failed internally ({type(exc).__name__}).", stage="worker", retryable=False)
            response = dict(protocolVersion=PROTOCOL_VERSION, id=request_id, ok=False, error=error)
        if backend.poisoned:
            response["retireWorker"] = True
        encoded = json.dumps(response, ensure_ascii=True, separators=(",", ":"))
        if len(encoded) > MAX_FRAME:
            encoded = json.dumps(dict(protocolVersion=PROTOCOL_VERSION, id=request_id, ok=False,
                                      error=dict(code="DOCUMENT_TOO_LARGE", message="IPC metadata exceeds its limit.", stage="ipc", retryable=False)))
        if not backend.poisoned:
            _release_request_memory(request, response)
        protocol.write(encoded + "\n")
        if backend.poisoned:
            protocol.flush()
            os._exit(3)
        if len(frame) > MAX_FRAME:
            return 2


if __name__ == "__main__":
    raise SystemExit(main())
