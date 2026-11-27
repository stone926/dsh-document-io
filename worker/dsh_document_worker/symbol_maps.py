import hashlib
import json
from pathlib import Path
import re

SYMBOL_MAPS_FILE = Path(__file__).with_name("symbol_maps.json")
_DATA = json.loads(SYMBOL_MAPS_FILE.read_text(encoding="utf-8"))


def _table_sha256(table):
    return hashlib.sha256(json.dumps(table, sort_keys=True, ensure_ascii=False).encode()).hexdigest()


def _font_table(key):
    entry = _DATA["fonts"][key]
    table = {int(byte): value for byte, value in entry["bytes"].items()}
    if _table_sha256(table) != entry["mapSha256"]:
        raise RuntimeError(f"Symbol table {key!r} does not match its locked digest.")
    return {"name": entry["name"], "bytes": table, "mapVersion": entry["mapVersion"],
            "mapSha256": entry["mapSha256"], "source": entry["source"],
            "verificationScope": entry["verificationScope"]}


SYMBOL_FONT_TABLES = {key: _font_table(key) for key in _DATA["fonts"]}
SYMBOL_TECHNICAL_GLYPHS = {int(byte): (name, SYMBOL_FONT_TABLES["symbol"]["bytes"][int(byte)])
                           for byte, name in _DATA["fonts"]["symbol"]["technicalGlyphNames"].items()}


def _evidence(key):
    return {name: value for name, value in SYMBOL_FONT_TABLES[key].items() if name not in ("name", "bytes")}


SYMBOL_BYTES = SYMBOL_FONT_TABLES["symbol"]["bytes"]
SYMBOL_EVIDENCE = _evidence("symbol")
SYMBOL_MAP_VERSION, SYMBOL_MAP_SHA256 = SYMBOL_EVIDENCE["mapVersion"], SYMBOL_EVIDENCE["mapSha256"]
WINGDINGS_BYTES = SYMBOL_FONT_TABLES["wingdings"]["bytes"]
WINGDINGS_MAP_VERSION = SYMBOL_FONT_TABLES["wingdings"]["mapVersion"]
WINGDINGS_2_BYTES = SYMBOL_FONT_TABLES["wingdings 2"]["bytes"]
WINGDINGS_2_MAP_VERSION = SYMBOL_FONT_TABLES["wingdings 2"]["mapVersion"]
WINGDINGS_3_BYTES = SYMBOL_FONT_TABLES["wingdings 3"]["bytes"]
WINGDINGS_3_MAP_VERSION = SYMBOL_FONT_TABLES["wingdings 3"]["mapVersion"]


def is_pua(char):
    value = ord(char)
    return (0xE000 <= value <= 0xF8FF or 0xF0000 <= value <= 0xFFFFD
            or 0x100000 <= value <= 0x10FFFD)


PRIVATE_USE = re.compile(r"[\ue000-\uf8ff\U000f0000-\U000ffffd\U00100000-\U0010fffd]")


_FONT_ALIASES = dict(_DATA["aliases"])


def canonical_symbol_font(font):
    return _FONT_ALIASES.get(str(font).casefold())


def symbol_marker(code):
    return f"[U+{code:04X}]"


def project_symbol_text(text, font=None, decode_bytes=False):
    output, mappings, unmapped = [], [], []
    canonical = canonical_symbol_font(font)
    for index, char in enumerate(text):
        eligible = is_pua(char) or decode_bytes and canonical and 0x20 <= ord(char) <= 0xFF
        if not eligible:
            output.append(char)
            continue
        mapped, proof = decode_symbol(font, f"{ord(char):04X}")
        record = dict(scalarIndex=index, sourceCodepoint=f"U+{ord(char):04X}", **proof)
        if mapped is None:
            marker = symbol_marker(ord(char))
            output.append(marker)
            unmapped.append(dict(record, marker=marker))
        else:
            output.append(mapped)
            if mapped != char:
                mappings.append(dict(record, decoded=mapped))
    return "".join(output), mappings, unmapped


def decode_symbol(font, code):
    evidence = {"font": font, "sourceCode": code, "encodingReduction": "none"}
    try:
        value = int(str(code), 16)
    except (ValueError, TypeError):
        return None, evidence
    evidence["codePoint"] = f"U+{value:04X}"
    if 0x100 <= value <= 0x10FFFF and not 0xD800 <= value <= 0xDFFF and not is_pua(chr(value)):
        evidence["basis"] = "source-unicode-codepoint"
        return chr(value), evidence
    table = SYMBOL_FONT_TABLES.get(canonical_symbol_font(font))
    if table is None:
        return None, evidence
    if 0xF000 <= value <= 0xF0FF:
        byte = value - 0xF000
        evidence["encodingReduction"] = f"{table['name']} F000 byte-offset"
    elif 0 <= value <= 0xFF:
        byte = value
        evidence["encodingReduction"] = f"{table['name']} direct-byte"
    else:
        return None, evidence
    mapped = table["bytes"].get(byte)
    if mapped is None:
        return None, evidence
    evidence.update({key: item for key, item in table.items() if key not in ("name", "bytes")})
    evidence["mappedByte"] = byte
    if canonical_symbol_font(font) == "symbol" and byte in SYMBOL_TECHNICAL_GLYPHS:
        evidence.update(glyphName=SYMBOL_TECHNICAL_GLYPHS[byte][0], component=True)
    return mapped, evidence


