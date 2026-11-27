import posixpath
from urllib.parse import unquote, urlsplit

from .errors import DocumentError


def resolve_target(owner, target):
    parsed = urlsplit(target)
    decoded = unquote(parsed.path)
    if parsed.scheme or parsed.netloc or parsed.query or not decoded or "\\" in decoded or "\0" in decoded or ":" in decoded:
        raise DocumentError("DOCUMENT_CORRUPT", "OPC relationship target is unsafe.")
    path = posixpath.normpath(decoded.lstrip("/") if decoded.startswith("/") else posixpath.join(posixpath.dirname(owner), decoded))
    if path in (".", "..") or path.startswith("../"):
        raise DocumentError("DOCUMENT_CORRUPT", "OPC relationship target escapes the package.")
    return path, parsed.fragment or None
