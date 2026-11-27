import hashlib
import importlib.metadata
import json
import platform
from . import (
    DEFAULT_MAX_ARTIFACT_BYTES, DEFAULT_MAX_IMAGE_BYTES, DEFAULT_MAX_SLIDES, DEFAULT_MAX_VIEW_BYTES,
    PRESENTATION_PARSER_VERSION, PRESENTATION_PROVENANCE_UNIT, PRESENTATION_STRUCTURE_SCHEMA,
    SERIALIZER_VERSION,
)
from .errors import DocumentError
from .validation import OFFICE_INPUT_LIMITS
from .process_owner import initialize_process_owner, process_owner_status

PRESENTATION_PACKAGES = ("python-pptx", "lxml", "pillow")
PRESENTATION_SETTINGS = OFFICE_INPUT_LIMITS | dict(maxLineChars=1200, maxDocumentPages=DEFAULT_MAX_SLIDES,
    maxViewBytes=DEFAULT_MAX_VIEW_BYTES, maxArtifactBytes=DEFAULT_MAX_ARTIFACT_BYTES,
    maxImageBytes=DEFAULT_MAX_IMAGE_BYTES, maxImagePixels=16_777_216, maxImageDimension=8192)


def digest(value):
    return hashlib.sha256(json.dumps(value, sort_keys=True, ensure_ascii=True).encode()).hexdigest()


def package_versions(packages):
    versions = {"python": platform.python_version()}
    for package in packages:
        try:
            versions[package] = importlib.metadata.version(package)
        except importlib.metadata.PackageNotFoundError:
            versions[package] = None
    return versions


class Backend:
    def __init__(self):
        initialize_process_owner()
        self.poisoned = False

    def health(self, config):
        versions = package_versions(PRESENTATION_PACKAGES)
        presentation = dict(parser=PRESENTATION_PARSER_VERSION, serializer=SERIALIZER_VERSION,
                            schema=PRESENTATION_STRUCTURE_SCHEMA, provenanceUnit=PRESENTATION_PROVENANCE_UNIT)
        parse_settings = {key: config.get(key, default) for key, default in PRESENTATION_SETTINGS.items()}
        from . import PROTOCOL_VERSION
        return dict(protocolVersion=PROTOCOL_VERSION, versions=versions, serializerVersion=SERIALIZER_VERSION,
                    parseFingerprint=digest(dict(presentation=presentation, versions=versions, options=parse_settings)),
                    presentation=presentation,
                    isolation=dict(pythonNetwork="socket-deny", processOwner=process_owner_status(),
                                   limitation="Python socket denial is not an OS sandbox; native code is not confined."))

    def parse(self, source, fmt, output, config, selection=None, value_origin="source-file", expected_fingerprint=None):
        if selection:
            raise DocumentError("DOCUMENT_INVALID_ARGUMENT", "Sheet and range apply only to workbook reads.", "parse")
        if fmt != "pptx":
            raise DocumentError("DOCUMENT_UNSUPPORTED_FORMAT", "The Python structural parser reads PPTX packages.", "parse")
        fingerprint = self.health(config)["parseFingerprint"]
        if expected_fingerprint and fingerprint != expected_fingerprint:
            raise DocumentError("DOCUMENT_BACKEND_CHANGED", "Parser identity changed before conversion; establish a new reading representation.", "parse")
        try:
            from .pptx_document import parse_presentation
        except ImportError as exc:
            raise DocumentError("DOCUMENT_BACKEND_UNAVAILABLE", "Presentation parsing dependencies are missing; run document setup.", "parse") from exc
        return parse_presentation(source, output, config, fingerprint)
