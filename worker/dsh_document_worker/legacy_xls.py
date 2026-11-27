import struct

from .errors import DocumentError


def worksheet_metadata(data, globals_bof, codepage, boundsheets, selected):
    def unavailable():
        raise DocumentError("DOCUMENT_PAGE_MAPPING_UNAVAILABLE", "Legacy worksheet name, kind, or visibility could not be verified.",
                            "inspect", reason="worksheet-mapping-unavailable", backend="legacy-container")

    if not globals_bof or not boundsheets:
        unavailable()
    version, subtype = struct.unpack_from("<HH", globals_bof)
    if version not in (0x0500, 0x0600) or subtype != 5:
        unavailable()
    found, names, offsets = None, set(), set()
    for order, payload in enumerate(boundsheets, 1):
        if len(payload) < 8:
            unavailable()
        offset, state, kind, length = struct.unpack_from("<IBBB", payload)
        if state > 2 or not 1 <= length <= 31 or offset + 8 > len(data) or offset in offsets:
            unavailable()
        if version == 0x0600:
            wide = payload[7]
            if wide not in (0, 1) or len(payload) != 8 + length * (1 + wide):
                unavailable()
            encoded, encoding = payload[8:], "utf-16le" if wide else "latin-1"
        else:
            if len(payload) != 7 + length:
                unavailable()
            encoded = payload[7:]
            encoding = {10000: "mac-roman", 32768: "mac-roman", 32769: "cp1252"}.get(codepage, f"cp{codepage}")
            if encoded.isascii():
                encoding = "ascii"
        try:
            name = encoded.decode(encoding)
        except (LookupError, UnicodeError):
            unavailable()
        key = name.upper()
        if key in names:
            unavailable()
        names.add(key)
        offsets.add(offset)
        if name == selected:
            bof, size, sheet_version, sheet_type = struct.unpack_from("<HHHH", data, offset)
            if bof != 0x0809 or size < 4 or sheet_version != version:
                unavailable()
            found = dict(name=name, order=order, state=("visible", "hidden", "veryHidden")[state],
                         type="worksheet" if kind == 0 and sheet_type == 0x0010 else "other")
    return found
