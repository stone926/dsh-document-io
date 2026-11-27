from bisect import bisect_right
import json
import struct


POLICY = "current-content-saved-results-v2"
SPECIFICATIONS = {
    "propertyOrder": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/d8b66123-1a3d-4e06-94c5-5ab16e9b6417",
    "propertyDefaults": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/9ac56e29-8488-4b0a-a009-86a26e2f175e",
    "styleInheritance": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/9258b41c-ff0a-4c96-a3a9-610664dabbeb",
    "StdfBase": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/df0f4654-071d-442f-8563-752d7e0285ef",
    "STSH": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/c8ee0f39-02c3-4caa-b27a-6a97600130fe",
    "Stshif": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/0e246123-e907-4ad1-9dfc-558512e2b052",
    "PAPX": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/580510b8-df7a-467e-a51c-0d71eb15c7cd",
    "tableMembership": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/e32f7b2f-4759-4e8f-9ef9-e0cdfd11a335",
    "characterProperties": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/7022285b-9621-42e9-ad4d-4e02c115ef18",
    "paragraphProperties": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/484822ee-a9d9-4af4-8423-29fda67a6a58",
    "fieldResultFlags": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/28ab752b-055a-4725-8797-159bba0d125c",
    "ToggleOperand": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/bc4ca98b-68ca-49dc-a091-1460e42d781e",
    "LSPD": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/fcdd2b79-9d47-4e0c-b1fd-705aeab88e41",
}
_VIEW = {0x0800: "deletedRevision", 0x0801: "insertedRevision", 0x0802: "fieldHidden",
         0x0811: "webHidden", 0x083C: "hidden"}
_EXCLUDE = ("deletedRevision", "fieldHidden", "webHidden", "hidden")
_CHAR_INERT = {
    0x6A03, 0x080A, 0x0855, 0x0856, 0x0806, 0x4804, 0x6805, 0x4807,
    0x6815, 0x6816, 0x6817, 0x4863, 0x6864, 0x4867,
    0x2A0C, 0x0835, 0x0836, 0x0837, 0x0838, 0x0839, 0x083A, 0x083B,
    0x2A3E, 0x8840, 0x2A42, 0x4A43, 0x4845, 0x2A48, 0x484B,
    0x4A4F, 0x4A50, 0x4A51, 0x4852, 0x2A53, 0x0854, 0x0858,
    0x085A, 0x085C, 0x085D, 0x4A5E, 0x485F, 0x4A60, 0x4A61,
    0x0868, 0x486D, 0x486E, 0x286F, 0x6870, 0x4873, 0x4874, 0x0875,
    0x2A86,
}
_PARA_INERT = {0x2403, 0x2431, 0x2461, 0x6467,
               0x840E, 0x840F, 0x8411, 0x845D, 0x845E, 0x8460}
_STYLE_CHAR_INERT = {
    0x4A43, 0x484B, 0x485F, 0x4A61, 0x486D, 0x486E, 0x4873, 0x4874,
    0x4A4F, 0x4A50, 0x4A51, 0x0835, 0x0836, 0x0837, 0x0838, 0x0839,
    0x083A, 0x083B, 0x2A3E, 0x8840, 0x4845, 0x2A48, 0x4852,
    0x2A53, 0x0854, 0x0858, 0x085C, 0x085D, 0x4A5E, 0x4A60,
    0x6870, 0x2A42,
}


class VisibilityUnknown(ValueError):
    def __init__(self, code, message, **details):
        super().__init__(message)
        self.code, self.details = code, details


def _need(data, offset, size):
    if offset < 0 or size < 0 or offset + size > len(data):
        raise VisibilityUnknown("DOC_FIELD_VISIBILITY_RANGE_INVALID", "Visibility structure exceeds its stream.", offset=offset, byteLength=size)


def _u16(data, offset):
    _need(data, offset, 2)
    return struct.unpack_from("<H", data, offset)[0]


def parse_lspd_operand(operand):
    if len(operand) != 4:
        raise ValueError("LSPD operand must be exactly 4 bytes.")
    dya, multiple = struct.unpack("<HH", operand)
    if multiple not in (0, 1) or 0x7BC0 < dya < 0x8440:
        raise ValueError("LSPD is outside its specified bounds.")
    spacing = dict(dyaLineRaw=dya, fMultLinespace=multiple)
    if dya >= 0x8440:
        spacing.update(mode="exact", twips=0x10000 - dya)
    elif multiple == 1:
        spacing.update(mode="multiple", numerator=dya, denominator=240)
    else:
        spacing.update(mode="minimum", minimumTwips=dya)
    return spacing


def _plc(data, stride, limit):
    if len(data) < 4 or (len(data) - 4) % (4 + stride):
        raise VisibilityUnknown("DOC_FIELD_VISIBILITY_PLC_INVALID", "Visibility PLC length is invalid.")
    count = (len(data) - 4) // (4 + stride)
    if count > limit:
        raise VisibilityUnknown("DOC_FIELD_VISIBILITY_BUDGET_EXCEEDED", "Visibility PLC count exceeds its budget.")
    cps = struct.unpack_from(f"<{count + 1}I", data)
    if any(a >= b for a, b in zip(cps, cps[1:])):
        raise VisibilityUnknown("DOC_FIELD_VISIBILITY_PLC_INVALID", "Visibility PLC coordinates are not increasing.")
    base = 4 * (count + 1)
    return cps, [data[base + i * stride:base + (i + 1) * stride] for i in range(count)]


class BinaryFieldVisibility:
    def __init__(self, document, table, parsed, config=None):
        self.document, self.table, self.parsed = document, table, parsed
        self.config = config or {}
        configured = self.config.get("maxWordFieldVisibilityWork")
        self.max_work = configured if configured is not None else max(1_000_000, 16 * parsed["mainChars"])
        self.work = 0
        self.pages, self.runs, self.styles, self.chains, self.paragraphs = {}, {}, {}, {}, {}
        flags = _u16(document, 10)
        if flags & (0x0100 | 0x8000):
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_ENCRYPTED", "Encrypted/obfuscated formatting cannot be proved.")
        self.table_name = "1Table" if flags & 0x0200 else "0Table"
        base = 34 + _u16(document, 32) * 2
        base += 2 + _u16(document, base) * 4
        self.pair_count, self.pair_base = _u16(document, base), base + 2
        _need(document, self.pair_base, self.pair_count * 8)
        self.pieces = parsed["pieces"]
        self.starts = [p["cpStart"] for p in self.pieces]
        self.prms, self.pcd_flags = self._piece_properties()
        self.btes = {}
        for kind, index in (("chpx", 12), ("papx", 13)):
            raw, meta = self.pair(index)
            self.btes[kind] = (*_plc(raw, 4, self.config.get("maxWordFieldVisibilityBteRecords", 200000)), meta)
        self._style_index()

    def tick(self, amount=1):
        self.work += amount
        if self.work > self.max_work:
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_BUDGET_EXCEEDED", "Visibility CP/property work exceeds its budget.", maxWork=self.max_work)

    def pair(self, index):
        if index >= self.pair_count:
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_FIB_INVALID", "Required formatting FIB pair is absent.", pairIndex=index)
        start, size = struct.unpack_from("<II", self.document, self.pair_base + index * 8)
        _need(self.table, start, size)
        return self.table[start:start + size], dict(stream=self.table_name, offset=start, byteLength=size, pairIndex=index)

    def _piece_properties(self):
        clx, meta = self.pair(33)
        if self.parsed["clx"] != dict(offset=meta["offset"], byteLength=len(clx)):
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_CLX_INVALID", "Live piece metadata disagrees with CLX.")
        cursor, count = 0, 0
        while cursor < len(clx) and clx[cursor] == 1:
            count += 1
            self.tick()
            size = _u16(clx, cursor + 1)
            _need(clx, cursor + 3, size)
            cursor += 3 + size
        _need(clx, cursor, 5)
        if clx[cursor] != 2 or struct.unpack_from("<I", clx, cursor + 1)[0] != 4 + 12 * len(self.pieces) or cursor + 9 + 12 * len(self.pieces) != len(clx):
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_CLX_INVALID", "CLX PCD table is inconsistent.")
        base = cursor + 5 + 4 * (len(self.pieces) + 1)
        return ([_u16(clx, base + i * 8 + 6) for i in range(len(self.pieces))],
                [_u16(clx, base + i * 8) for i in range(len(self.pieces))])

    def piece(self, cp):
        self.tick()
        i = bisect_right(self.starts, cp) - 1
        if not 0 <= cp < self.parsed["mainChars"] or i < 0 or cp >= self.pieces[i]["cpEnd"]:
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_CP_INVALID", "Visibility CP is outside the live main story.", cp=cp)
        return i, self.pieces[i]

    def code(self, cp):
        _, piece = self.piece(cp)
        fc = piece["offset"] + (cp - piece["cpStart"]) * piece["width"]
        _need(self.document, fc, piece["width"])
        return int.from_bytes(self.document[fc:fc + piece["width"]], "little")

    def zero_prms(self, start, end):
        lo, _ = self.piece(start)
        hi, _ = self.piece(end - 1)
        for i in range(lo, hi + 1):
            self.tick()
            if self.prms[i] or self.pcd_flags[i] & 4:
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_PRM_UNSUPPORTED", "Visibility range overlaps unsupported piece properties.", pieceIndex=i, prm=self.prms[i], pcdFlags=self.pcd_flags[i])

    def prls(self, raw, offset, kind):
        result, cursor = [], 0
        sizes = {0: 1, 1: 1, 2: 2, 3: 4, 4: 2, 5: 2, 7: 3}
        while cursor < len(raw):
            self.tick()
            if len(result) >= self.config.get("maxWordFieldVisibilitySprms", 256):
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_BUDGET_EXCEEDED", "Formatting SPRM count exceeds its budget.")
            opcode = _u16(raw, cursor)
            size = sizes.get(opcode >> 13)
            if size is None:
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_SPRM_UNSUPPORTED", "Variable-length formatting cannot be proved.", opcode=f"0x{opcode:04X}", offset=offset + cursor)
            _need(raw, cursor + 2, size)
            operand = raw[cursor + 2:cursor + 2 + size]
            if kind == "para" and opcode == 0x6412:
                try:
                    line_spacing = parse_lspd_operand(operand)
                except ValueError as error:
                    raise VisibilityUnknown("DOC_FIELD_VISIBILITY_SPRM_INVALID", "Line spacing is outside its specified range.", opcode="0x6412", offset=offset + cursor) from error
                result.append(dict(opcode="0x6412", value=int.from_bytes(operand, "little"), operandHex=operand.hex(), streamOffset=offset + cursor, lineSpacing=line_spacing))
                cursor += 2 + size
                continue
            allowed = (_CHAR_INERT | _VIEW.keys()) if kind == "char" else (_STYLE_CHAR_INERT | {0x083C}) if kind == "style-char" else _PARA_INERT
            if opcode not in allowed:
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_SPRM_UNSUPPORTED", "Formatting operation is outside the admission profile.", opcode=f"0x{opcode:04X}", offset=offset + cursor)
            value = int.from_bytes(operand, "little")
            if opcode in _VIEW and value not in (0, 1):
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_TOGGLE_UNSUPPORTED", "Style-relative visibility toggle cannot be proved.", opcode=f"0x{opcode:04X}", value=value)
            if opcode == 0x4A61 and value > 3276:
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_SPRM_INVALID", "Complex-script font size is outside the specified range.", opcode="0x4A61", value=value)
            if opcode == 0x2A86 and value not in (0, 1, 2, 4):
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_SPRM_INVALID", "Font substitution category is outside the specified range.", opcode="0x2A86", value=value)
            result.append(dict(opcode=f"0x{opcode:04X}", value=value, operandHex=operand.hex(), streamOffset=offset + cursor))
            cursor += 2 + size
        return result

    def _style_index(self):
        raw, self.style_meta = self.pair(1)
        if len(raw) > self.config.get("maxWordFieldStyleBytes", 4 * 1024**2):
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_BUDGET_EXCEEDED", "STSH bytes exceed their budget.")
        header, count, base_size = _u16(raw, 0), _u16(raw, 2), _u16(raw, 4)
        if header < 18 or not 15 <= count < 0xFFE or base_size not in (10, 18):
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_STYLE_INVALID", "STSH header has unsupported bounds or base size.")
        if count > self.config.get("maxWordFieldStyles", 4093):
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_BUDGET_EXCEEDED", "Style count exceeds its budget.")
        _need(raw, 2, header)
        self.style_meta.update(cbStshi=header, count=count, baseSize=base_size)
        self.style_raw, self.style_base_size, self.style_slices = raw, base_size, []
        cursor = 2 + header
        for _ in range(count):
            self.tick()
            size = _u16(raw, cursor)
            _need(raw, cursor + 2, size)
            self.style_slices.append((cursor + 2, size))
            cursor += 2 + size
        if cursor != len(raw):
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_STYLE_INVALID", "STSH has unexplained trailing bytes.")

    def style(self, index):
        if index in self.styles:
            return self.styles[index]
        if not 0 <= index < len(self.style_slices):
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_STYLE_INVALID", "Style index is outside STSH.", istd=index)
        start, size = self.style_slices[index]
        if not size and index == 0xA:
            value = dict(istd=index, sti=None, kind=2, parentIstd=0xFFF, revisionMarked=False,
                         stream=self.table_name, streamOffset=self.style_meta["offset"] + start,
                         byteLength=0, stdfHex="", paragraphProperties=[], characterProperties=[])
            self.styles[index] = value
            return value
        raw = self.style_raw[start:start + size]
        _need(raw, 0, self.style_base_size + 4)
        word0, word1, word2 = struct.unpack_from("<HHH", raw)
        kind, parent, cupx = word1 & 15, word1 >> 4, word2 & 15
        revision = self.style_base_size == 18 and bool(_u16(raw, 10) & 0x1000)
        if _u16(raw, 6) != size or revision or kind not in (1, 2) or cupx != (2 if kind == 1 else 1):
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_STYLE_UNSUPPORTED", "Style type, revision state or UPX count is unsupported.", istd=index)
        length = _u16(raw, self.style_base_size)
        name_end = self.style_base_size + 2 + 2 * length
        _need(raw, name_end, 2)
        if raw[name_end:name_end + 2] != b"\0\0":
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_STYLE_INVALID", "Style name is not terminated.", istd=index)
        cursor, upx = name_end + 2, []
        for _ in range(cupx):
            n = _u16(raw, cursor)
            _need(raw, cursor + 2, n + n % 2)
            upx.append((raw[cursor + 2:cursor + 2 + n], self.style_meta["offset"] + start + cursor + 2))
            cursor += 2 + n + n % 2
        if cursor != len(raw):
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_STYLE_INVALID", "Style UPX boundaries are inconsistent.", istd=index)
        para, char = [], []
        if kind == 1:
            payload, offset = upx[0]
            if _u16(payload, 0) != index:
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_STYLE_INVALID", "Paragraph style UPX has inconsistent istd.", istd=index)
            para = self.prls(payload[2:], offset + 2, "para")
        payload, offset = upx[-1]
        char = self.prls(payload, offset, "style-char")
        value = dict(istd=index, sti=word0 & 0xFFF, kind=kind, parentIstd=parent, revisionMarked=False,
                     stream=self.table_name, streamOffset=self.style_meta["offset"] + start,
                     byteLength=size, stdfHex=raw[:self.style_base_size].hex(), paragraphProperties=para, characterProperties=char)
        self.styles[index] = value
        return value

    def style_chain(self, index, kind):
        key = index, kind
        if key in self.chains:
            return self.chains[key]
        chain, seen = [], set()
        while index != 0xFFF:
            self.tick()
            if index in seen or len(chain) >= self.config.get("maxWordFieldStyleDepth", 64):
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_STYLE_INVALID", "Style inheritance cycles or exceeds its depth budget.", istd=index)
            seen.add(index)
            style = self.style(index)
            if style["kind"] != kind:
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_STYLE_INVALID", "Style inheritance changes style kind.", istd=index)
            chain.append(style)
            index = style["parentIstd"]
        self.chains[key] = chain
        return chain

    def formatting(self, cp, kind):
        _, piece = self.piece(cp)
        fc = piece["offset"] + (cp - piece["cpStart"]) * piece["width"]
        fcs, pns, meta = self.btes[kind]
        bi = bisect_right(fcs, fc) - 1
        if not 0 <= bi < len(pns) or fc + piece["width"] > fcs[bi + 1]:
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_FKP_INVALID", "Character is outside live formatting BTE ranges.", cp=cp, kind=kind)
        pn = int.from_bytes(pns[bi], "little") & 0x3FFFFF
        key = kind, pn
        if key not in self.pages:
            if len(self.pages) >= self.config.get("maxWordFieldVisibilityPages", 20000):
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_BUDGET_EXCEEDED", "Formatting page cache exceeds its budget.",
                                        maxPages=self.config.get("maxWordFieldVisibilityPages", 20000))
            _need(self.document, pn * 512, 512)
            page = self.document[pn * 512:(pn + 1) * 512]
            count = page[511]
            if not 1 <= count <= (0x65 if kind == "chpx" else 0x1D):
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_FKP_INVALID", "Formatting page run count is invalid.", pageNumber=pn, kind=kind)
            ends = struct.unpack_from(f"<{count + 1}I", page)
            if any(a >= b for a, b in zip(ends, ends[1:])) or ends[-1] > len(self.document):
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_FKP_INVALID", "Formatting page text ranges are invalid.", pageNumber=pn)
            index_end = 4 * (count + 1) + count * (1 if kind == "chpx" else 13)
            pointers = [page[4 * (count + 1) + i * (1 if kind == "chpx" else 13)] * 2 for i in range(count)]
            chunks, end = {}, index_end
            for po in sorted(set(pointers) - {0}):
                if po < end:
                    raise VisibilityUnknown("DOC_FIELD_VISIBILITY_FKP_INVALID", "Formatting property chunks overlap their index or another chunk.")
                cb = page[po]
                if kind == "chpx":
                    start, n = po + 1, cb
                else:
                    if not cb:
                        _need(page[:511], po, 2)
                        if not page[po + 1]:
                            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_FKP_INVALID", "Extended PAPX size must be nonzero.")
                    start, n = (po + 1, 2 * cb - 1) if cb else (po + 2, 2 * page[po + 1])
                _need(page[:511], start, n)
                chunks[po] = (page[start:start + n], pn * 512 + start)
                end = start + n
            self.pages[key] = ends, pointers, chunks
        ends, pointers, chunks = self.pages[key]
        ri = bisect_right(ends, fc) - 1
        if not 0 <= ri < len(pointers) or fc + piece["width"] > ends[ri + 1]:
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_FKP_INVALID", "Character does not fit a formatting run.", cp=cp)
        po = pointers[ri]
        if kind == "papx" and (not po or ends[ri + 1] != fc + piece["width"]):
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_PARAGRAPH_UNSUPPORTED", "PAPX does not end exactly after its paragraph mark.", cp=cp)
        run_key = kind, pn, ri
        if run_key not in self.runs:
            payload, offset = chunks[po] if po else (b"", pn * 512)
            istd = _u16(payload, 0) if kind == "papx" else None
            properties = self.prls(payload[2:] if kind == "papx" else payload, offset + (2 if kind == "papx" else 0), "para" if kind == "papx" else "char")
            self.runs[run_key] = dict(stream="WordDocument", pageNumber=pn, runIndex=ri, fcRange=[ends[ri], ends[ri + 1]],
                                     grpprlOffset=offset, grpprlHex=payload.hex(), istd=istd, properties=properties)
        return self.runs[run_key]

    def paragraph(self, begin, end):
        stop = end
        while stop < self.parsed["mainChars"] and self.code(stop) != 13:
            if self.code(stop) in (7, 11, 12):
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_PARAGRAPH_UNSUPPORTED", "Table/section/style-separator paragraph needs additional formatting evaluation.")
            stop += 1
        if stop >= self.parsed["mainChars"]:
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_PARAGRAPH_UNSUPPORTED", "No live paragraph mark follows the field.")
        if stop in self.paragraphs:
            para = self.paragraphs[stop]
            if begin >= para["cpRange"][0]:
                return para
        start = begin
        while start and self.code(start - 1) != 13:
            start -= 1
        for cp in range(start, stop):
            if self.code(cp) in (7, 11, 12, 13):
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_PARAGRAPH_UNSUPPORTED", "Field crosses a paragraph or includes table/section/style-separator content.")
        self.zero_prms(start, stop + 1)
        papx = self.formatting(stop, "papx")
        chain = self.style_chain(papx["istd"], 1)
        default_char = self.style_chain(0xA, 2)
        if any(int(p["opcode"], 16) in _VIEW for style in default_char for p in style["characterProperties"]):
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_STYLE_UNSUPPORTED", "Default character style changes visibility; application order is outside this profile.")
        flags = {name: False for name in _VIEW.values()}
        declarations = {name: set() for name in flags}
        for style in chain:
            for prl in style["characterProperties"]:
                op = int(prl["opcode"], 16)
                if op in _VIEW:
                    declarations[_VIEW[op]].add(bool(prl["value"]))
        for name, values in declarations.items():
            if len(values) > 1:
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_STYLE_CONFLICT", "Inherited style visibility declarations conflict; precedence is not inferred.", property=name)
            if values:
                flags[name] = next(iter(values))
        para = dict(cpRange=[start, stop + 1], markCp=stop, papx=papx, styleChain=chain,
                    defaultCharacterStyleChain=default_char, baseFlags=flags, tableDepth=0,
                    styleTable=self.style_meta, tableDepthBasis="complete direct PAPX contains only verified non-table/non-list properties; zero PCD.PRM")
        self.paragraphs[stop] = para
        return para

    def analyze(self, entry):
        if entry.get("mappingStatus") != "mapped":
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_UNMAPPED", "Unmapped or unsafe source field cannot be admitted.")
        end_flags = entry.get("endFlags")
        if not isinstance(end_flags, int) or end_flags & ~0x1C != 0x80:
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_FLAGS_UNSUPPORTED", "Field display, structure or private-result flags are outside the saved-result profile.")
        begin, end = entry["beginCp"], entry["endCp"]
        para = self.paragraph(begin, end)
        self.zero_prms(begin, end + 1)
        spans, semantic_states, boundary_deleted = [], [], []
        for cp in range(begin, end + 1):
            run = self.formatting(cp, "chpx")
            if spans and spans[-1]["pageNumber"] == run["pageNumber"] and spans[-1]["runIndex"] == run["runIndex"]:
                spans[-1]["cpRange"][1] = cp + 1
                continue
            flags = dict(para["baseFlags"])
            for prl in run["properties"]:
                opcode = int(prl["opcode"], 16)
                if opcode in _VIEW:
                    flags[_VIEW[opcode]] = bool(prl["value"])
            span = dict(**run, cpRange=[cp, cp + 1], effectiveFlags=flags)
            spans.append(span)
        hidden = []
        for span in spans:
            flags = span["effectiveFlags"]
            if span["cpRange"][0] <= begin < span["cpRange"][1] or span["cpRange"][0] <= end < span["cpRange"][1]:
                boundary_deleted.append(flags["deletedRevision"])
            if span["cpRange"][0] < end and span["cpRange"][1] > entry["separatorCp"]:
                semantic_states.append(flags)
                hidden.extend(name for name in _EXCLUDE if flags[name])
        excluded_states = {any(flags[name] for name in _EXCLUDE) for flags in semantic_states}
        semantic_deleted = {flags["deletedRevision"] for flags in semantic_states}
        if len(excluded_states) != 1 or len(semantic_deleted) != 1 or any(value not in semantic_deleted for value in boundary_deleted):
            raise VisibilityUnknown("DOC_FIELD_VISIBILITY_MIXED", "Field result has mixed visibility or revision boundaries; substitution is not admitted.")
        excluded = next(iter(excluded_states))
        return dict(policy=POLICY, status="excluded" if excluded else "accepted", currentViewVisibility="excluded" if excluded else "visible",
                    savedResultFlags=dict(raw=end_flags, resultsDirty=bool(end_flags & 0x04), resultsEdited=bool(end_flags & 0x08), locked=bool(end_flags & 0x10),
                        interpretation="Saved source result; editing and recalculation flags do not establish freshness or trigger evaluation."),
                    paragraph=para, directCharacterRuns=spans, excludedBy=sorted(set(hidden)),
                    basis="Defaults and verified styles followed by complete direct CHPX; zero PCD.PRM; no table/list/reset/permutation evaluation required.",
                    policyScope="Stored source content; hidden/web-hidden/field-hidden/deleted content is excluded; insertions and saved results are retained without execution.",
                    normalizedCorrespondence="unknown", specifications=SPECIFICATIONS)


def apply_field_visibility(document, table, parsed, entries, config=None):
    if not entries:
        return []
    issues, output_bytes = [], 0
    max_output = (config or {}).get("maxWordFieldVisibilityEvidenceBytes", 32 * 1024**2)
    try:
        context = BinaryFieldVisibility(document, table, parsed, config)
        context_error = None
    except VisibilityUnknown as error:
        context, context_error = None, error
    for entry in entries:
        try:
            if entry.get('sourceKind') == 'eq-instruction':
                proof = entry.get('eqVisibilityEvidence', {})
                if entry.get('mappingStatus') != 'mapped' or proof.get('status') not in ('accepted', 'excluded'):
                    raise VisibilityUnknown('DOC_EQ_VISIBILITY_UNAVAILABLE', 'Original EQ instruction has no complete source display proof.')
                entry.update(currentViewVisibility=proof['currentViewVisibility'], currentViewAdmission=proof['status'], visibilityEvidence=proof)
                continue
            if context_error:
                raise context_error
            if output_bytes >= max_output:
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_BUDGET_EXCEEDED", "Visibility evidence exceeds its output-byte budget.")
            proof = context.analyze(entry)
            output_bytes += len(json.dumps(proof, ensure_ascii=False).encode("utf-8"))
            if output_bytes > max_output:
                raise VisibilityUnknown("DOC_FIELD_VISIBILITY_BUDGET_EXCEEDED", "Visibility evidence exceeds its output-byte budget.")
            entry["currentViewVisibility"] = proof["currentViewVisibility"]
            entry["currentViewAdmission"] = proof["status"]
            entry["visibilityEvidence"] = proof
        except VisibilityUnknown as error:
            detail = dict(code=error.code, message=str(error), details=error.details, beginCp=entry.get("beginCp"))
            entry.update(currentViewVisibility="unknown", currentViewAdmission="not-established",
                         visibilityEvidence=dict(policy=POLICY, status="unknown", diagnostics=[detail], normalizedCorrespondence="unknown", specifications=SPECIFICATIONS))
            issues.append(detail)
    return issues
