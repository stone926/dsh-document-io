from pathlib import Path, PurePosixPath
import struct
import zipfile
from .errors import DocumentError
from .exhaustion import handling_memory_exhaustion

OFFICE_INPUT_LIMITS = dict(maxInputBytes=100 * 1024**2, maxArchiveEntries=50000,
                           maxUncompressedBytes=1024**3, maxXmlBytes=512 * 1024**2)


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


def inspect_source(source, expected, config, page_limit=True, sheet=None):
    if source.stat().st_size > config.get("maxInputBytes", OFFICE_INPUT_LIMITS["maxInputBytes"]):
        raise DocumentError("DOCUMENT_TOO_LARGE", "Document exceeds the input byte limit.")
    with source.open("rb") as stream:
        header = stream.read(1024)
    if header.startswith(b"PK\x03\x04"):
        inspection = inspect_zip(source, config, page_limit)
    elif header.startswith(bytes.fromhex("d0cf11e0a1b11ae1")):
        return inspect_legacy(source, expected, config, page_limit=page_limit, sheet=sheet)
    else:
        raise DocumentError("DOCUMENT_TYPE_MISMATCH", "Document signature does not match a supported format.")
    if expected and inspection["format"] != expected:
        raise DocumentError("DOCUMENT_TYPE_MISMATCH", "Document signature does not match the requested format.")
    return inspection


def cfb_recovery_warnings(ole):
    warnings = []
    for _exception_type, message in getattr(ole, "parsing_issues", ()):
        warnings.append(f"CFB parser recovered from a metadata defect: {message}.")
    return warnings


def inspect_zip(source, config, page_limit=True):
    try:
        from .format_detection import detect_format
        with zipfile.ZipFile(source) as archive:
            infos = archive.infolist()
            if len(infos) > config.get("maxArchiveEntries", OFFICE_INPUT_LIMITS["maxArchiveEntries"]):
                raise DocumentError("DOCUMENT_TOO_LARGE", "Office package has too many entries.")
            names, total = set(), 0
            for info in infos:
                name = info.filename
                if name in names or name.startswith(("/", "\\")) or ".." in PurePosixPath(name).parts or "\\" in name or ":" in name or "\0" in name:
                    raise DocumentError("DOCUMENT_CORRUPT", "Office package contains invalid or duplicate entry names.")
                names.add(name)
                total += info.file_size
                if info.flag_bits & 1:
                    raise DocumentError("DOCUMENT_ENCRYPTED", "Encrypted ZIP entries are unsupported.")
                if info.file_size > config.get("maxArtifactBytes", 512 * 1024**2) or total > config.get("maxUncompressedBytes", OFFICE_INPUT_LIMITS["maxUncompressedBytes"]) or info.file_size > max(1, info.compress_size) * 200:
                    raise DocumentError("DOCUMENT_TOO_LARGE", "Office package exceeds expansion or compression limits.")
            fmt = detect_format(source, config)["format"]
            result = dict(format=fmt, pageCount=None, slideCount=None, hiddenSlides=[],
                          locationKind="structural" if fmt == "docx" else "slide" if fmt == "pptx" else "worksheet-cell", warnings=[])
            if fmt != "pptx":
                return result
            from .pptx_package import PresentationParts
            try:
                budget = config.get("maxDocumentPages", 200) if page_limit else 100_000
                parts = PresentationParts(archive, config, budget)
                live_slides = len(parts.listed)
                slide_count = len(parts.prefix)
                truncated = live_slides - slide_count
                result.update(pageCount=slide_count, slideCount=slide_count, hiddenSlides=parts.hidden_slides(),
                              liveSlideCount=live_slides, truncatedSlideCount=truncated,
                              pageMapping="truncated" if truncated else "source-order-verified")
                if truncated:
                    result["warnings"].append(
                        f"Presentation lists {live_slides} source slides; the first {slide_count} are recorded in source order and {truncated} are omitted by the slide budget.")
            except DocumentError as exc:
                if handling_memory_exhaustion():
                    raise
                if exc.code == "DOCUMENT_TOO_LARGE":
                    raise
                result["warnings"].append("Presentation source slide metadata could not be read; source-slide image mapping is unavailable.")
                result["pageMapping"] = "unavailable"
            except Exception:
                if handling_memory_exhaustion():
                    raise
                result["warnings"].append("Presentation source slide metadata could not be read; source-slide image mapping is unavailable.")
                result["pageMapping"] = "unavailable"
            return result
    except (DocumentError, MemoryError):
        raise
    except Exception as exc:
        raise DocumentError("DOCUMENT_CORRUPT", "Office package format metadata cannot be read.") from exc


PPT_PACKAGE_ATOMS = frozenset({0x0428})


def inspect_legacy(source, expected, config, page_limit=True, sheet=None):
    def reject(reason, message, code="DOCUMENT_UNSUPPORTED_FORMAT"):
        raise DocumentError(code, message, "inspect", reason=reason, backend="legacy-container")
    try:
        import olefile
        with source.open("rb") as stream:
            header = stream.read(512)
        if len(header) != 512:
            reject("corrupt", "CFB header is truncated.", "DOCUMENT_CORRUPT")
        major = struct.unpack_from("<H", header, 26)[0]
        sector_shift = struct.unpack_from("<H", header, 30)[0]
        if (major, sector_shift) not in ((3, 9), (4, 12)) or source.stat().st_size % (1 << sector_shift):
            reject("legacy-container-alignment-invalid", "CFB sector size or file alignment is invalid.", "DOCUMENT_CORRUPT")
        with olefile.OleFileIO(source, raise_defects=olefile.DEFECT_FATAL, write_mode=False) as ole:
            paths = ole.listdir(streams=True, storages=True)
            if len(paths) > config.get("maxArchiveEntries", 50000):
                reject("legacy-budget-exceeded", "CFB directory exceeds its entry budget.", "DOCUMENT_TOO_LARGE")
            lowered = {"/".join(p).lower() for p in paths}
            if "encryptedpackage" in lowered or "encryptioninfo" in lowered:
                reject("encrypted", "Encrypted Office packages are unsupported.", "DOCUMENT_ENCRYPTED")
            formats = []
            if ole.exists("WordDocument"):
                formats.append("doc")
            if ole.exists("Workbook") or ole.exists("Book"):
                formats.append("xls")
            if ole.exists("PowerPoint Document"):
                formats.append("ppt")
            if len(formats) != 1:
                reject("type-mismatch", "CFB streams do not identify the requested binary Office format.", "DOCUMENT_TYPE_MISMATCH")
            fmt = formats[0]
            streams, actual = {}, 0
            for path in ole.listdir():
                size = ole.get_size(path)
                if size > 64 * 1024**2 or actual + size > 100 * 1024**2:
                    reject("legacy-budget-exceeded", "CFB streams exceed their byte budget.", "DOCUMENT_TOO_LARGE")
                with ole.openstream(path) as stream:
                    data = stream.read(size + 1)
                if len(data) != size:
                    reject("corrupt", "CFB stream length is invalid.", "DOCUMENT_CORRUPT")
                actual += len(data)
                streams["/".join(path)] = data
            if fmt == "doc":
                data = streams["WordDocument"]
                if len(data) < 32 or struct.unpack_from("<H", data)[0] != 0xA5EC:
                    reject("corrupt", "Word binary header is invalid.", "DOCUMENT_CORRUPT")
                flags = struct.unpack_from("<H", data, 10)[0]
                if flags & (0x0100 | 0x8000):
                    reject("encrypted", "Encrypted Word binary files are unsupported.", "DOCUMENT_ENCRYPTED")
                if not ole.exists("1Table" if flags & 0x0200 else "0Table"):
                    reject("corrupt", "Word binary table stream is missing.", "DOCUMENT_CORRUPT")
            elif fmt == "xls":
                data = streams.get("Workbook", streams.get("Book"))
                offset, records, bof = 0, 0, False
                globals_bof, codepage, boundsheets, in_globals = None, None, [], True
                while offset < len(data):
                    if offset + 4 > len(data):
                        if not any(data[offset:]):
                            break
                        reject("corrupt", "BIFF record header is truncated.", "DOCUMENT_CORRUPT")
                    kind, size = struct.unpack_from("<HH", data, offset)
                    offset += 4
                    if kind == 0 and size == 0 and not any(data[offset:]):
                        break
                    if size > 8224 or offset + size > len(data):
                        reject("corrupt", "BIFF record size is invalid.", "DOCUMENT_CORRUPT")
                    payload = data[offset:offset + size]
                    offset += size
                    records += 1
                    if records > 1_000_000:
                        reject("legacy-budget-exceeded", "BIFF records exceed their count budget.", "DOCUMENT_TOO_LARGE")
                    if records == 1:
                        bof = kind in (0x0809, 0x0409, 0x0209, 0x0009)
                        if bof:
                            if len(payload) < 4:
                                reject("corrupt", "BIFF workbook BOF payload is truncated.", "DOCUMENT_CORRUPT")
                            if kind == 0x0809:
                                globals_bof = payload
                    if kind == 0x002F:
                        reject("encrypted", "Encrypted BIFF workbooks are unsupported.", "DOCUMENT_ENCRYPTED")
                    if sheet is not None and in_globals:
                        if kind == 0x000A:
                            in_globals = False
                        elif kind == 0x0042 and size == 2:
                            codepage = struct.unpack("<H", payload)[0]
                        elif kind == 0x0085:
                            if len(boundsheets) >= config.get("maxWorkbookSheets", 256):
                                reject("legacy-budget-exceeded", "BIFF worksheet metadata exceeds its count budget.", "DOCUMENT_TOO_LARGE")
                            boundsheets.append(payload)
                if not bof:
                    reject("corrupt", "BIFF workbook BOF is missing.", "DOCUMENT_CORRUPT")
            else:
                data = streams["PowerPoint Document"]
                current = streams.get("Current User", b"")
                if len(current) >= 16 and struct.unpack_from("<I", current, 12)[0] == 0xF3D1C4DF:
                    reject("encrypted", "Encrypted PowerPoint files are unsupported.", "DOCUMENT_ENCRYPTED")
                records = 0
                def check_records(start, end, depth=0):
                    nonlocal records
                    if depth > 64:
                        reject("legacy-budget-exceeded", "PPT record nesting exceeds its depth budget.", "DOCUMENT_TOO_LARGE")
                    offset = start
                    while offset < end:
                        if offset + 8 > end:
                            reject("corrupt", "PPT record header is truncated.", "DOCUMENT_CORRUPT")
                        flags, kind, size = struct.unpack_from("<HHI", data, offset)
                        offset += 8
                        if offset + size > end:
                            reject("corrupt", "PPT record length is invalid.", "DOCUMENT_CORRUPT")
                        records += 1
                        if records > 1_000_000:
                            reject("legacy-budget-exceeded", "PPT records exceed their count budget.", "DOCUMENT_TOO_LARGE")
                        if kind == 0x2F14:
                            reject("encrypted", "Encrypted PowerPoint files are unsupported.", "DOCUMENT_ENCRYPTED")
                        if flags & 0xF == 0xF and kind not in PPT_PACKAGE_ATOMS:
                            check_records(offset, offset + size, depth + 1)
                        offset += size
                check_records(0, len(data))
                if not records:
                    reject("corrupt", "PowerPoint record stream is empty.", "DOCUMENT_CORRUPT")
            result = dict(format=fmt, pageCount=None, slideCount=None, hiddenSlides=[],
                          locationKind="normalized-structural", warnings=cfb_recovery_warnings(ole),
                          legacyInspection="bounded-container-metadata",
                          pageMapping="unavailable" if fmt == "ppt" else None)
            if fmt == "xls" and sheet is not None:
                from .legacy_xls import worksheet_metadata
                if in_globals or ole.exists("Workbook") and ole.exists("Book"):
                    reject("worksheet-mapping-unavailable", "The active BIFF workbook globals could not be verified.", "DOCUMENT_PAGE_MAPPING_UNAVAILABLE")
                result["worksheet"] = worksheet_metadata(data, globals_bof, codepage, boundsheets, sheet)
            if fmt == "ppt":
                from .legacy_ppt import slide_metadata
                try:
                    result.update(slide_metadata(streams["PowerPoint Document"], streams.get("Current User", b""),
                                                 config.get("maxDocumentPages", 200) if page_limit else 100_000,
                                                 include_order=page_limit))
                except DocumentError as exc:
                    if handling_memory_exhaustion():
                        raise
                    if exc.code != "DOCUMENT_PAGE_MAPPING_UNAVAILABLE":
                        raise
                    result["warnings"].append("Live PPT source order or hidden-slide metadata could not be verified; source-slide image mapping is unavailable.")
            return result
    except DocumentError:
        raise
    except ImportError as exc:
        raise DocumentError("DOCUMENT_BACKEND_UNAVAILABLE", "CFB validation dependency olefile is missing.", reason="legacy-validator-unavailable") from exc
    except Exception as exc:
        raise DocumentError("DOCUMENT_CORRUPT", "Legacy CFB container or Office records are corrupt.", reason="legacy-container-invalid") from exc
