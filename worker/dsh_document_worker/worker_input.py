from pathlib import Path
from .errors import DocumentError


def positive_int(value, name, default, maximum):
    value = default if value is None else value
    if isinstance(value, bool) or not isinstance(value, int) or not 1 <= value <= maximum:
        raise DocumentError("DOCUMENT_INVALID_ARGUMENT", f"{name} must be an integer between 1 and {maximum}.")
    return value


def controlled_path(value, root, *, exists=False):
    if not isinstance(value, str) or not Path(value).is_absolute():
        raise DocumentError("DOCUMENT_INVALID_ARGUMENT", "Worker paths must be absolute controlled paths.")
    path = Path(value).resolve()
    if path == root or not path.is_relative_to(root):
        raise DocumentError("DOCUMENT_INVALID_ARGUMENT", "Worker path is outside its private root.")
    if exists and (not path.is_file() or path.is_symlink()):
        raise DocumentError("DOCUMENT_CORRUPT", "Input snapshot is unavailable.")
    return path


def cfb_recovery_warnings(ole):
    return [f"CFB parser recovered from a metadata defect: {message}."
            for _, message in getattr(ole, "parsing_issues", ())]
