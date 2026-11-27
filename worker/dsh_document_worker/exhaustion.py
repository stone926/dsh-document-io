import errno
import os
import re
import sys

_LIBXML_NO_MEMORY = 2
_LIBXML_INTERNAL_ERROR = 1
_LIBXML_SIZE_LIMIT = re.compile(r"huge text node|overflow prevented|too long|too big")
_EXPAT_NO_MEMORY = 1
_WINDOWS_COMMIT_LIMIT = 1455
_WINDOWS_MEMORY_ERRORS = (8, 14, _WINDOWS_COMMIT_LIMIT)
_PILLOW_NO_MEMORY = frozenset(f"{text} when {operation} image file"
                              for text in ("out of memory", "out of memory error")
                              for operation in ("reading", "writing"))


def _instance(error, module, name):
    loaded = sys.modules.get(module)
    kind = getattr(loaded, name, None) if loaded is not None else None
    return kind is not None and isinstance(error, kind)


def _system_texts():
    texts = {os.strerror(errno.ENOMEM)}
    if os.name == "nt":
        import ctypes
        texts.update(ctypes.FormatError(code).strip() for code in _WINDOWS_MEMORY_ERRORS)
    return tuple(text for text in texts if text)


def _failed_allocation(error):
    if isinstance(error, MemoryError):
        return True
    if isinstance(error, OSError):
        return (error.errno == errno.ENOMEM or getattr(error, "winerror", None) in _WINDOWS_MEMORY_ERRORS
                or (error.errno is None and len(error.args) == 1 and isinstance(error.args[0], str)
                    and error.args[0] in _PILLOW_NO_MEMORY))
    if isinstance(error, ImportError):
        message = str(error)
        return any(text in message for text in _system_texts())
    if _instance(error, "lxml.etree", "LxmlError"):
        code, message = getattr(error, "code", None), getattr(error, "msg", None)
        if code == _LIBXML_NO_MEMORY:
            return not (isinstance(message, str) and _LIBXML_SIZE_LIMIT.search(message))
        return code == _LIBXML_INTERNAL_ERROR and message is None
    if _instance(error, "xml.etree.ElementTree", "ParseError") or _instance(error, "xml.parsers.expat", "ExpatError"):
        return getattr(error, "code", None) == _EXPAT_NO_MEMORY
    return False


def memory_exhausted(error):
    pending, seen = [error], set()
    while pending:
        current = pending.pop()
        if current is None or id(current) in seen:
            continue
        if _failed_allocation(current):
            return True
        seen.add(id(current))
        pending.extend((current.__cause__, current.__context__))
    return False


def handling_memory_exhaustion():
    return memory_exhausted(sys.exc_info()[1])
