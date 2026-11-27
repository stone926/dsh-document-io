from collections import Counter
from hashlib import sha256
from io import BytesIO
import math
import struct
import unicodedata
from .latex_readability import normalize_latex, script_base


class AxMathError(ValueError):
    def __init__(self, message, offset=0, code="AXMATH_INVALID_DATA"):
        super().__init__(message)
        self.offset, self.code = offset, code


CONTINUATION_MARKERS = frozenset({0, 1})


TEMPLATES = {0x80: 2, 0x88: 1, 0xAD: 1, 0xAE: 1, 0xAF: 2,
             0xBF: 2, 0x151: 1, 0x155: 1}
SYMBOLS = {0x412: "+", 0x413: "-", 0x414: r"\cdot{}",
           0x415: r"\times{}", 0x419: "=", 0x41D: r"\approx{}",
           0x428: r"\ll{}"}
HEADER = struct.Struct("<IBHIII")


class Reader:
    def __init__(self, data):
        self.data, self.pos = data, 0
        self.diagnostics, self.records, self.metadata = [], [], {}
        self.stopped, self.failure_start = False, None
        self.skipped_records = []

    def take(self, count):
        if count < 0 or self.pos + count > len(self.data):
            raise AxMathError(f"Truncated AxMath Contents: need {count} byte(s)", self.pos)
        value = self.data[self.pos:self.pos + count]
        self.pos += count
        return value

    def warn(self, code, message, offset, **details):
        self.diagnostics.append(dict(code=code, message=message, offset=offset, **details))

    def cstring(self):
        start = self.pos
        if self.take(3) != b"\xff\xfe\xff":
            raise AxMathError("Unsupported AxMath CString encoding", start, "AXMATH_ENCODING_UNSUPPORTED")
        count = self.take(1)[0]
        if count == 255:
            count = int.from_bytes(self.take(2), "little")
            if count == 65535:
                count = int.from_bytes(self.take(4), "little")
        if count > 32768:
            raise AxMathError("AxMath CString exceeds the character budget", start, "AXMATH_BUDGET_EXCEEDED")
        try:
            text = self.take(count * 2).decode("utf-16-le", "strict")
        except UnicodeError as error:
            raise AxMathError("Invalid Unicode AxMath CString", start) from error
        return dict(value=text, offset=start, byteLength=self.pos-start)

    def sequence(self, depth=0):
        nodes = []
        while not self.stopped:
            start = self.pos
            try:
                if depth > 96 or len(self.records) >= 50000:
                    raise AxMathError("AxMath record/nesting budget exceeded", start, "AXMATH_BUDGET_EXCEEDED")
                marker = self.take(1)[0]
                if marker == 0:
                    return nodes
                if marker != 1:
                    raise AxMathError(f"Unknown AxMath sequence marker {marker:#x}", start, "AXMATH_RECORD_UNSUPPORTED")
                kind, style, glyph, color, flags, count = HEADER.unpack(self.take(HEADER.size))
                node = dict(kind=kind, style=style, glyph=glyph, color=color, flags=flags,
                            count=count, start=start)
                self.records.append(node)
                if kind in (1, 2, 0x65) or kind >= 0x400:
                    if count:
                        raise AxMathError("AxMath leaf record has a nonzero child count", start)
                elif kind in (6, 7):
                    if count > 100000:
                        raise AxMathError("AxMath outline exceeds the point budget", start, "AXMATH_BUDGET_EXCEEDED")
                    points = self.take(count*9)
                    shape_start = self.pos
                    shape = self.take(38)
                    node.update(glyph=int.from_bytes(shape[32:34], "little"),
                                outlinePoints=count, outlineSha256=sha256(points).hexdigest(),
                                outlineMetadataHex=shape.hex(), glyphOffset=shape_start+32)
                    if not all(math.isfinite(v) for v in struct.unpack("<8f", shape[:32])):
                        self.warn("AXMATH_OUTLINE_METADATA", "Non-finite outline metadata", shape_start)
                    if shape[34:] != b"\0"*4:
                        self.warn("AXMATH_OUTLINE_METADATA", "Unrecognized outline metadata flags", shape_start+34)
                elif 0x80 <= kind < 0x400:
                    if count > 128:
                        raise AxMathError("AxMath template exceeds the slot budget", start, "AXMATH_BUDGET_EXCEEDED")
                    if kind in TEMPLATES and count != TEMPLATES[kind]:
                        raise AxMathError(f"AxMath template {kind:#x} has an unsupported slot count {count}", start,
                                          "AXMATH_TEMPLATE_UNSUPPORTED")
                    rows, row_metadata = [], []
                    for _ in range(count):
                        row_start = self.pos
                        try:
                            meta = self.take(HEADER.size)
                        except AxMathError as error:
                            self.warn(error.code, str(error), error.offset)
                            rows.append([dict(kind="unknown", label=f"{error.code} at byte {error.offset}", start=row_start)])
                            self.stopped, self.failure_start = True, row_start
                            break
                        row_metadata.append(dict(offset=row_start, hex=meta.hex()))
                        if any(meta):
                            self.warn("AXMATH_ROW_METADATA", "Unrecognized AxMath row metadata", row_start)
                        rows.append(self.sequence(depth+1))
                        if self.stopped:
                            break
                    node.update(rows=rows, rowMetadata=row_metadata)
                else:
                    following = self.data[self.pos] if self.pos < len(self.data) else None
                    if count or following not in CONTINUATION_MARKERS:
                        raise AxMathError(f"Unsupported AxMath record {kind:#x}", start, "AXMATH_RECORD_UNSUPPORTED")
                    self.skipped_records.append(dict(kind=kind, offset=start, byteLength=self.pos - start))
                    self.warn("AXMATH_RECORD_UNSUPPORTED",
                              f"Unsupported AxMath record {kind:#x}; its header was skipped and decoding continued.",
                              start, recordStatus="skipped-record", recordKind=kind)
                    node = dict(kind="unknown", label=f"AxMath record {kind:#x}", start=start)
                node["end"] = self.pos
                nodes.append(node)
            except AxMathError as error:
                self.warn(error.code, str(error), error.offset)
                nodes.append(dict(kind="unknown", label=f"{error.code} at byte {error.offset}", start=start))
                self.stopped, self.failure_start = True, start
        return nodes


def _latex(nodes, reader):
    from .omml_latex import latex_text

    def unknown(label, node, code="AXMATH_LATEX_PARTIAL"):
        reader.warn(code, label, node.get("start", 0))
        return r"\text{[" + latex_text(label) + "]}"

    def scalar(node):
        code = node["glyph"]
        if code < 32 or unicodedata.category(chr(code)) in {"Cc", "Cs", "Co"}:
            return unknown(f"AxMath unresolved character U+{code:04X}", node)
        value = latex_text(chr(code))
        return r"\mathrm{"+value+"}" if node["kind"] == 1 and chr(code).isascii() and chr(code).isalpha() else value

    def content(items):
        pieces = []
        for node in items:
            kind = node["kind"]
            if kind == "unknown":
                pieces.append(r"\text{["+latex_text(node["label"])+"]}")
                continue
            extra = ""
            if node["style"] or node["flags"]:
                extra = unknown("AxMath unrecognized node style/flags", node)
            if kind in (1, 2, 6, 7):
                value = scalar(node)
            elif kind == 0x65:
                value = r"\," if not (node["glyph"] or node["color"] or node["flags"] or node["style"]) else unknown("AxMath spacing variant", node)
            elif kind >= 0x400:
                value = SYMBOLS.get(kind)
                if value is None:
                    value = unknown(f"AxMath symbol {kind:#x}", node)
                if node["glyph"]:
                    value += unknown("AxMath symbol with unexpected character data", node)
            else:
                rows = [content(row) for row in node["rows"]]
                while len(rows) < TEMPLATES.get(kind, 0):
                    rows.append(unknown("AxMath missing template slot", node))
                if node["glyph"]:
                    extra += unknown("AxMath template with unexpected character data", node)
                if kind == 0x80:
                    value = r"\frac{"+rows[0]+"}{"+rows[1]+"}"
                elif kind == 0x88:
                    value = r"\sqrt{"+rows[0]+"}"
                elif kind in (0xAD, 0xAE, 0xAF):
                    if not pieces:
                        value = unknown("AxMath script has no preceding base", node)
                    else:
                        base = pieces.pop()
                        value = script_base(base)
                    if kind in (0xAD, 0xAF):
                        value += "^{"+rows[0]+"}"
                    if kind in (0xAE, 0xAF):
                        value += "_{"+rows[0 if kind == 0xAE else 1]+"}"
                elif kind == 0xBF:
                    value = "{}^{"+rows[0]+"}_{"+rows[1]+"}"
                elif kind in (0x151, 0x155):
                    left, right = ("(", ")") if kind == 0x151 else ("|", "|")
                    value = r"\left"+left+rows[0]+r"\right"+right
                else:
                    value = unknown(f"AxMath template {kind:#x}", node)+"{"+" ; ".join(rows)+"}"
            pieces.append(value+extra)
        return "".join(pieces)
    return content(nodes)


def parse_axmath_contents(data):
    if len(data) > 1_000_000:
        raise AxMathError("AxMath Contents exceeds the 1 MB budget", code="AXMATH_BUDGET_EXCEEDED")
    reader = Reader(data)
    nodes, dimensions, header_end = [], None, None
    try:
        fonts, preset = reader.cstring(), reader.cstring()
        settings_start = reader.pos
        settings = reader.take(392)
        reader.metadata.update(fonts=fonts, fontPreset=preset,
                               settings=dict(offset=settings_start, byteLength=len(settings), sha256=sha256(settings).hexdigest()))
        root_start = reader.pos
        root = reader.take(23)
        reader.metadata["root"] = dict(offset=root_start, byteLength=len(root), hex=root.hex())
        if root != b"\x01"+b"\0"*22:
            raise AxMathError("Unsupported AxMath root/settings layout", root_start, "AXMATH_LAYOUT_UNSUPPORTED")
        header_end = reader.pos
        nodes = reader.sequence()
        if not reader.stopped:
            end = reader.pos
            if reader.take(1) != b"\0":
                raise AxMathError("Unsupported AxMath root terminator", end)
            dimensions = struct.unpack("<ff", reader.take(8))
            if not all(math.isfinite(x) and x >= 0 for x in dimensions):
                raise AxMathError("Invalid AxMath stored dimensions", reader.pos-8)
    except AxMathError as error:
        reader.warn(error.code, str(error), error.offset)
        reader.stopped, reader.failure_start = True, error.offset
        nodes.append(dict(kind="unknown", label=f"{error.code} at byte {error.offset}", start=error.offset))
    if not reader.stopped and reader.pos != len(data):
        reader.warn("AXMATH_TRAILING_DATA", "Uninterpreted bytes after AxMath dimensions", reader.pos)
        reader.failure_start = reader.pos
        nodes.append(dict(kind="unknown", label="AxMath trailing data", start=reader.pos))
    text = _latex(nodes, reader)
    if not text.strip():
        reader.warn("AXMATH_EMPTY_OUTPUT", "AxMath contains no decoded mathematical content", reader.pos)
        text = r"\text{[AxMath empty equation]}"
    readable = normalize_latex(text)
    text = readable["text"]
    ranges = []
    for record in reader.skipped_records:
        remaining = data[record["offset"]:record["offset"]+record["byteLength"]]
        ranges.append(dict(offset=record["offset"], byteLength=len(remaining), sha256=sha256(remaining).hexdigest(),
                           previewHex=remaining[:32].hex(), previewTruncated=len(remaining)>32,
                           recordStatus="skipped-record"))
    if reader.failure_start is not None:
        remaining = data[reader.failure_start:]
        ranges.append(dict(offset=reader.failure_start, byteLength=len(remaining), sha256=sha256(remaining).hexdigest(),
                           previewHex=remaining[:32].hex(), previewTruncated=len(remaining)>32))
    parsed = not reader.stopped and reader.pos == len(data)
    return dict(text=text, diagnostics=reader.diagnostics, sourceCoverage="partial" if reader.diagnostics else "accounted",
                provenance=dict(backend="axmath-static-latex", version="axmath-static-latex-v2", format="AxMath Contents observed CArchive grammar",
                                readability=readable["provenance"],
                                bytes=len(data), sha256=sha256(data).hexdigest(), consumedBytes=reader.pos, headerBytes=header_end,
                                records=dict(Counter(str(n["kind"]) for n in reader.records)), metadata=reader.metadata,
                                storedDimensions=list(dimensions) if dimensions else None, mathematicalContent="partial" if reader.diagnostics else "decoded",
                                sourceFullyParsed=parsed, uninterpretedRanges=ranges, fallbackRequired=bool(reader.diagnostics),
                                mathematicalEquivalence="not-independently-verified",
                                layoutNotes=["The private grammar is limited to the observed settings/root serialization and supported record families.",
                                             "Fonts, colors, precise spacing, outline geometry and exact placement are not reconstructed."]))


def decode_axmath(payload):
    import olefile
    if len(payload) > 8*1024*1024:
        raise AxMathError("Embedded AxMath object exceeds the 8 MB budget", code="AXMATH_BUDGET_EXCEEDED")
    with olefile.OleFileIO(BytesIO(payload), write_mode=False, raise_defects=olefile.DEFECT_FATAL) as ole:
        if not ole.exists("Contents"):
            raise AxMathError("Embedded AxMath object has no Contents stream", code="AXMATH_STREAM_MISSING")
        stream = ole.openstream("Contents").read(1_000_001)
    result = parse_axmath_contents(stream)
    result["provenance"].update(stream="Contents", streamOffset=0, streamBytes=len(stream),
                                streamSha256=sha256(stream).hexdigest(), objectSha256=sha256(payload).hexdigest())
    for diagnostic in result["diagnostics"]:
        diagnostic["streamOffset"] = diagnostic["offset"]
    for source in result["provenance"]["uninterpretedRanges"]:
        source["streamOffset"] = source["offset"]
    return result
