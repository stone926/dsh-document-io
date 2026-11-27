import json
from contextlib import ExitStack
from tempfile import SpooledTemporaryFile
from zipfile import BadZipFile, ZipFile

from lxml import etree

from . import DEFAULT_MAX_ARTIFACT_BYTES, DEFAULT_MAX_SLIDES, DEFAULT_MAX_VIEW_BYTES, SERIALIZER_VERSION
from .errors import DocumentError
from .pptx_package import PresentationParts
from .serializer import serialize_slides
from .validation import inspect_source
from .exhaustion import handling_memory_exhaustion

MAX_STRUCTURE_BYTES = 128 * 1024**2
PACKAGE_MEMORY_BYTES = 16 * 1024**2


def _prepare(source, scratch, audit, warnings, config, slide_limit):
    with ZipFile(source) as archive:
        parts = PresentationParts(archive, config, slide_limit)
        source, slide_numbers = parts.prepare(source, scratch())
    try:
        from .pptx_compat import flatten_alternate_content
        return flatten_alternate_content(source, scratch(), audit, slide_numbers=slide_numbers, max_xml_bytes=parts.xml_limit)
    except (BadZipFile, etree.LxmlError, KeyError, ValueError):
        if handling_memory_exhaustion():
            raise
        audit.clear()
        warnings.append("PPTX AlternateContent normalization failed. Structural extraction used the admitted source parts.")
        return source, 0, 0, 0


def parse_presentation(source, output, config, fingerprint):
    info = inspect_source(source, "pptx", dict(maxDocumentPages=DEFAULT_MAX_SLIDES, maxArtifactBytes=DEFAULT_MAX_ARTIFACT_BYTES) | config)
    if not info["pageCount"]:
        raise DocumentError("DOCUMENT_PAGE_MAPPING_UNAVAILABLE", "The source does not provide a readable slide list.", "parse")
    warnings = list(info["warnings"])
    if info.get("embeddedObjects"):
        warnings.append("Embedded objects are not interpreted by structural extraction.")
    audit = {}
    try:
        from pptx.exc import PackageNotFoundError
        from .pptx_reader import read_presentation
    except ImportError as exc:
        raise DocumentError("DOCUMENT_BACKEND_UNAVAILABLE", "Presentation parsing dependencies are missing; run document setup.", "parse") from exc
    output.mkdir(parents=True, exist_ok=True)
    with ExitStack() as packages:
        def scratch():
            return packages.enter_context(SpooledTemporaryFile(max_size=PACKAGE_MEMORY_BYTES, dir=output))
        try:
            prepared, alternate_count, math_count, math_partial = _prepare(source, scratch, audit, warnings, config, info["pageCount"])
            reading = read_presentation(prepared, output, config, info["pageCount"])
        except (BadZipFile, PackageNotFoundError, etree.XMLSyntaxError, KeyError, ValueError) as exc:
            raise DocumentError("DOCUMENT_CORRUPT", "The presentation package could not be read; it may be corrupt.", "parse") from exc
    structure = reading.structure
    if len(structure["pages"]) != info["pageCount"]:
        raise DocumentError("DOCUMENT_PAGE_MAPPING_UNAVAILABLE", "The recorded slide count does not match the source slide list.", "parse")
    warnings.extend(reading.warnings)
    from .pptx_table_fill import fill_pptx_table_cells
    _, sources = fill_pptx_table_cells(structure)
    text, index = serialize_slides(reading.sequence, info["pageCount"], config.get("maxLineChars", 1200),
                                   config.get("maxViewBytes", DEFAULT_MAX_VIEW_BYTES), frozenset(sources))
    def encode(data):
        return json.dumps(data, ensure_ascii=False, separators=(",", ":"), allow_nan=False).encode("utf-8")
    files = {"document.json": encode(structure), "view.txt": text.encode("utf-8"), "line-index.json": encode(index)}
    if len(files["document.json"]) > MAX_STRUCTURE_BYTES:
        raise DocumentError("DOCUMENT_TOO_LARGE", "Structured document exceeds its artifact limit.", "parse")
    artifacts = dict(document="document.json", view="view.txt", index="line-index.json")
    if audit:
        files["compatibility-audit.json"] = encode(audit)
        artifacts["compatibilityAudit"] = "compatibility-audit.json"
        warnings.extend(f"{entry['code']}: " + json.dumps(entry, ensure_ascii=False) for entry in audit.get("alerts", []))
    remaining_bytes = config.get("maxArtifactBytes", DEFAULT_MAX_ARTIFACT_BYTES) - sum(map(len, files.values()))
    if remaining_bytes < 0:
        raise DocumentError("DOCUMENT_TOO_LARGE", "Presentation artifacts exceed the total artifact byte budget.", "parse")
    if reading.picture_store.entries:
        artifacts["pictures"] = reading.picture_store.write_manifest(remaining_bytes)
    for name, payload in files.items():
        (output / name).write_bytes(payload)
    if alternate_count or math_count or math_partial or reading.shape_grids:
        warnings.append(f"PPTX reading normalized {alternate_count} AlternateContent branch(es) and "
                        f"{math_count} Office Math object(s) ({math_partial} partial math conversion(s)), "
                        f"and detected {reading.shape_grids} grouped text table(s).")
    if not text.strip() or all(block.get("generated") for block in index["blocks"]):
        warnings.append("No structural text was extracted; blank-page versus unsupported-content quality is unknown.")
    return dict(artifacts=artifacts, format="pptx", pageCount=info["pageCount"], page=None, pageKind=None,
                profile="whole-document-1", processing="complete", locationKind=info["locationKind"],
                totalLines=index["totalLines"],
                coverage=dict(body="parser-success",
                              furniture="extracted" if "furniture" in reading.layers else "not-extracted",
                              notes="extracted" if "notes" in reading.layers else "not-extracted",
                              visualObjects="placeholders", quality="unknown"),
                warnings=sorted(set(warnings)), parserFingerprint=fingerprint, serializerVersion=SERIALIZER_VERSION)
