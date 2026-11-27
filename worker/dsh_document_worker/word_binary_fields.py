from bisect import bisect_right
from base64 import b64encode
from copy import deepcopy
from hashlib import sha256
import json
import struct

from dsh_document_worker.word_mtef import decode_equation_native_stream, MtefError
from .errors import DocumentError
from .exhaustion import handling_memory_exhaustion
from .word_binary_pictures import decode_picf_png, BinaryPictureError


SPECIFICATIONS = {
    "ObjectPool": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/f7983581-d107-4a1f-b5f7-f3650e777c04",
    "DirectCharacterFormatting": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/be58bf9c-d1d3-40cc-91ee-36452d7939b2",
    "CharacterProperties": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/7022285b-9621-42e9-ad4d-4e02c115ef18",
    "Plcfld": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/751b09bb-72f0-45ef-8e87-666dea68219f",
    "grffldEnd": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/28ab752b-055a-4725-8797-159bba0d125c",
    "PlcBteChpx": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/e8121c61-b84e-496c-8213-0dabb3e49d7c",
    "ChpxFkp": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/f5f10f04-d4cc-4ebd-86df-0de6d227675c",
    "PnFkpChpx": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/0ba67316-ce25-4c87-b0cc-bd63d58466bd",
    "Sprm": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/099eb99c-a927-4caf-a80c-66254ea83d6a",
    "PICFAndOfficeArtData": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/dedb7505-8cc4-4053-aa2d-431b18d4bd97",
}

_INDEPENDENT = {
    0x0800, 0x0801, 0x0802, 0x4804, 0x6805, 0x0806, 0x4807,
    0x2A0C, 0x0811, 0x6815, 0x6816, 0x0818, 0x0819,
    0x0835, 0x0836, 0x0837, 0x0838, 0x0839, 0x083A, 0x083B, 0x083C,
    0x2A3E, 0x8840, 0x2A42, 0x4A43, 0x4845, 0x2A48,
    0x4A4A, 0x484B, 0x4A4F, 0x4A50, 0x4A51,
    0x2A53, 0x0854, 0x286F, 0x6870, 0x486D, 0x4873,
    0x4A61,
    0x2A86,
}
_IDENTITY = {0x6A03, 0x080A, 0x0855, 0x0856}
_VIEW = {0x0800: "deleted-revision", 0x0801: "inserted-revision",
         0x0802: "field-hidden", 0x0811: "web-hidden", 0x083C: "hidden"}
_OLE_TYPES = {0x38: "LINK", 0x3A: "EMBED", 0x57: "CONTROL"}

DEFAULT_MAX_BINARY_FIELDS = 200000
DEFAULT_FIELD_CONTROL_SCAN_CHARACTERS = 100 * 1024**2


class FieldMappingError(ValueError):
    def __init__(self, code, message, **details):
        super().__init__(message)
        self.code, self.details = code, details


def _need(data, start, length, stream):
    if start < 0 or length < 0 or start + length > len(data):
        raise FieldMappingError("DOC_FIELD_RANGE_INVALID", "Structure extends outside its stream.",
                                stream=stream, offset=start, byteLength=length)


def _u16(data, offset, stream="WordDocument"):
    _need(data, offset, 2, stream)
    return struct.unpack_from("<H", data, offset)[0]


def _plc(raw, stride, limit, name):
    if len(raw) < 4 or (len(raw) - 4) % (4 + stride):
        raise FieldMappingError("DOC_FIELD_PLC_INVALID", "PLC byte length is invalid.", structure=name)
    count = (len(raw) - 4) // (4 + stride)
    if count > limit:
        raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "PLC count exceeds its budget.", structure=name, count=count)
    cps = struct.unpack_from(f"<{count + 1}I", raw)
    if any(a >= b for a, b in zip(cps, cps[1:])):
        raise FieldMappingError("DOC_FIELD_PLC_INVALID", "PLC coordinates are not strictly increasing.", structure=name)
    base = (count + 1) * 4
    return cps, [raw[base + i * stride:base + (i + 1) * stride] for i in range(count)]


def _prls(raw, offset, limit):
    result, cursor = [], 0
    sizes = {0: 1, 1: 1, 2: 2, 3: 4, 4: 2, 5: 2, 7: 3}
    while cursor < len(raw):
        if len(result) >= limit:
            raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "SPRM count exceeds its budget.")
        opcode = _u16(raw, cursor, "WordDocument/CHPX")
        length = sizes.get(opcode >> 13)
        if length is None:
            raise FieldMappingError("DOC_FIELD_SPRM_UNSUPPORTED", "Variable-length SPRM has no verified decoder.",
                                    opcode=f"0x{opcode:04X}", offset=offset + cursor)
        _need(raw, cursor + 2, length, "WordDocument/CHPX")
        operand = raw[cursor + 2:cursor + 2 + length]
        if opcode not in _INDEPENDENT | _IDENTITY:
            raise FieldMappingError("DOC_FIELD_SPRM_UNSUPPORTED", "SPRM semantics are not verified for field identity.",
                                    opcode=f"0x{opcode:04X}", offset=offset + cursor)
        if opcode == 0x4A61 and int.from_bytes(operand, "little") > 3276:
            raise FieldMappingError("DOC_FIELD_SPRM_INVALID", "Complex-script font size is outside the specified range.",
                                    opcode="0x4A61", offset=offset + cursor)
        if opcode == 0x2A86 and operand[0] not in (0, 1, 2, 4):
            raise FieldMappingError("DOC_FIELD_SPRM_INVALID", "Font substitution category is outside the specified range.",
                                    opcode="0x2A86", offset=offset + cursor)
        result.append(dict(opcode=f"0x{opcode:04X}", operandHex=operand.hex(),
                           value=int.from_bytes(operand, "little", signed=opcode == 0x6A03),
                           streamOffset=offset + cursor))
        cursor += 2 + length
    return result


def read_equation_fields(ole, document, table, parsed, config=None, *, decode_equations=True):
    config = config or {}
    entries, issues = [], []
    result = dict(entries=entries, issues=issues, story="body", mappingMethod="PlcfldMom-CLX-PCD-CHPX-sprmCPicLocation",
                  currentViewVisibility="unknown", currentViewAdmission="not-established",
                  boundaries=["Only main-story PlcfldMom fields are mapped.",
                              "Only zero PCD.PRM and verified fixed-length character SPRMs are supported.",
                              "Nested, private, zombie and malformed fields retain diagnostics without storage binding.",
                              "QUOTE (35) cached pictures require a single U+0001, direct picture identity, and a sole inline pib property; arguments are never evaluated.",
                              "All main-story field control characters must be listed in PlcfldMom; omitted controls make nesting unproved.",
                              "Effective styles, revisions, hidden text and document field-view settings are not evaluated.",
                              "Original field identity does not establish a normalized DOCX object identity."],
                  specifications=SPECIFICATIONS)
    max_fields = config.get("maxWordBinaryFields", DEFAULT_MAX_BINARY_FIELDS)
    max_records = config.get("maxWordFieldRecords", max_fields * 3)
    max_pages = config.get("maxWordFieldChpxPages", 20000)
    max_work = config.get("maxWordFieldPieceVisits")
    if max_work is None:
        max_work = 3 * parsed["mainChars"] + 16 * max_fields
    max_stream = min(config.get("maxWordFieldEquationBytes", 1_000_028), 1_000_028)
    max_total = config.get("maxWordFieldEquationTotalBytes", 128 * 1024**2)
    max_returned = config.get("maxWordFieldEquationResultBytes", 32 * 1024**2)
    max_depth = config.get("maxWordFieldDepth", 64)
    work, total_bytes, returned_bytes = 0, 0, 0
    picture_data, picture_cache, picture_sizes, picture_total, picture_returned = None, {}, {}, 0, 0

    def issue(error, entry=None):
        value = dict(code=error.code, message=str(error), details=error.details)
        if entry is not None:
            value["beginCp"] = entry["beginCp"]
            entry["diagnostics"].append(deepcopy(value))
        issues.append(value)

    try:
        flags = _u16(document, 10)
        table_name = "1Table" if flags & 0x0200 else "0Table"
        if flags & (0x0100 | 0x8000) or ole.exists("EncryptedPackage"):
            raise FieldMappingError("DOC_FIELD_ENCRYPTED", "Encrypted or obfuscated OLE-storage identity is unavailable.")
        offset = 34 + _u16(document, 32) * 2
        offset += 2 + _u16(document, offset) * 4
        pair_count = _u16(document, offset)
        pair_base = offset + 2
        _need(document, pair_base, pair_count * 8, "WordDocument")

        def pair(index):
            if index >= pair_count:
                raise FieldMappingError("DOC_FIELD_FIB_INVALID", "Required FIB pair is absent.", pairIndex=index)
            start, size = struct.unpack_from("<II", document, pair_base + index * 8)
            _need(table, start, size, table_name)
            return table[start:start + size], dict(stream=table_name, offset=start, byteLength=size, pairIndex=index)

        raw, field_meta = pair(16)
        result["fieldTable"] = field_meta
        if not raw:
            return result
        cps, records = _plc(raw, 2, max_records, "PlcfldMom")
        if not records:
            return result
        listed_controls = set(cps[:-1])
        pieces = parsed["pieces"]
        starts = [p["cpStart"] for p in pieces]

        def cp_piece(cp):
            nonlocal work
            work += 1
            if work > max_work:
                raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "CP/piece lookup budget exceeded.")
            index = bisect_right(starts, cp) - 1
            if not 0 <= cp < parsed["mainChars"] or index < 0 or cp >= pieces[index]["cpEnd"]:
                raise FieldMappingError("DOC_FIELD_CP_INVALID", "Field CP is outside a live main-story text piece.", cp=cp)
            return index, pieces[index]

        def code_at(cp):
            _, piece = cp_piece(cp)
            fc = piece["offset"] + (cp - piece["cpStart"]) * piece["width"]
            _need(document, fc, piece["width"], "WordDocument")
            return int.from_bytes(document[fc:fc + piece["width"]], "little")

        stack = []
        for record_index, (cp, record) in enumerate(zip(cps, records)):
            tag = record[0] & 31
            if tag not in (0x13, 0x14, 0x15) or code_at(cp) != tag:
                raise FieldMappingError("DOC_FIELD_CONTROL_INVALID", "Plcfld and live text field controls disagree.", cp=cp, fldHex=record.hex())
            if tag == 0x13:
                if len(stack) >= max_depth:
                    raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "Field nesting budget exceeded.", depth=len(stack))
                entry = dict(beginCp=cp, separatorCp=None, endCp=None, fieldType=record[1],
                             fieldTypeName=_OLE_TYPES.get(record[1]), depth=len(stack), containsNestedField=False,
                             parentBeginCp=stack[-1]['beginCp'] if stack else None,
                             mappingStatus="unmapped", storagePath=None, equation=None, picture=None, diagnostics=[],
                             currentViewVisibility="unknown", currentViewAdmission="not-established",
                             provenance=dict(fieldBegin=dict(**field_meta, recordHex=record.hex(), recordIndex=record_index,
                                 cpOffset=field_meta["offset"] + record_index * 4,
                                 fldOffset=field_meta["offset"] + len(cps) * 4 + record_index * 2)))
                if stack:
                    stack[-1]["containsNestedField"] = True
                entries.append(entry)
                stack.append(entry)
            elif tag == 0x14:
                if not stack or stack[-1]["separatorCp"] is not None:
                    raise FieldMappingError("DOC_FIELD_CONTROL_INVALID", "Orphan or repeated field separator.", cp=cp)
                stack[-1]["separatorCp"] = cp
                stack[-1]["provenance"]["separatorFldHex"] = record.hex()
            else:
                if not stack:
                    raise FieldMappingError("DOC_FIELD_CONTROL_INVALID", "Orphan field end.", cp=cp)
                entry = stack.pop()
                entry.update(endCp=cp, endFlags=record[1], cachedResultCpRange=None if entry["separatorCp"] is None else [entry["separatorCp"] + 1, cp])
                entry["locator"] = dict(kind="doc-binary-field", stream="WordDocument", cpStart=entry["beginCp"], cpEnd=cp + 1,
                    beginCp=entry["beginCp"], separatorCp=entry["separatorCp"], endCp=cp,
                    resultCpStart=None if entry["separatorCp"] is None else entry["separatorCp"] + 1, resultCpEnd=cp)
                entry["provenance"]["endFldHex"] = record.hex()
                if bool(record[1] & 0x80) != (entry["separatorCp"] is not None) or bool(record[1] & 0x40) != bool(entry["depth"]):
                    raise FieldMappingError("DOC_FIELD_FLAGS_INVALID", "Field nesting/separator flags disagree with field structure.", cp=cp)
        if stack:
            raise FieldMappingError("DOC_FIELD_CONTROL_INVALID", "Field list contains an unterminated field.")

        scan_budget = config.get("maxWordFieldControlScanCharacters", DEFAULT_FIELD_CONTROL_SCAN_CHARACTERS)
        scanned, proved_chars = 0, 0
        for piece in pieces:
            limit = min(piece["cpEnd"], parsed["mainChars"])
            if limit <= piece["cpStart"]:
                continue
            length = limit - piece["cpStart"]
            allowed = max(0, min(length, scan_budget - scanned))
            if allowed:
                raw = document[piece["offset"]:piece["offset"] + allowed * piece["width"]]
                for tag in (0x13, 0x14, 0x15):
                    pattern = bytes((tag,)) if piece["width"] == 1 else bytes((tag, 0))
                    position = raw.find(pattern)
                    while position >= 0:
                        if position % piece["width"] == 0:
                            cp = piece["cpStart"] + position // piece["width"]
                            if cp not in listed_controls:
                                raise FieldMappingError("DOC_FIELD_CONTROL_UNLISTED", "Main story contains an unlisted field control; field nesting is not proved.", cp=cp)
                        position = raw.find(pattern, position + 1)
                scanned += allowed
                proved_chars = max(proved_chars, piece["cpStart"] + allowed)
            if allowed < length:
                break
        else:
            proved_chars = parsed["mainChars"]

        clx, clx_meta = pair(33)
        if parsed["clx"] != dict(offset=clx_meta["offset"], byteLength=len(clx)):
            raise FieldMappingError("DOC_FIELD_CLX_INVALID", "Piece metadata and FIB CLX disagree.")
        cursor, prc_count = 0, 0
        while cursor < len(clx) and clx[cursor] == 1:
            prc_count += 1
            if prc_count > config.get("maxWordFieldPrcRecords", 10000):
                raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "CLX PRC record budget exceeded.")
            length = _u16(clx, cursor + 1, table_name)
            _need(clx, cursor + 3, length, table_name)
            cursor += 3 + length
        _need(clx, cursor, 5, table_name)
        if clx[cursor] != 2:
            raise FieldMappingError("DOC_FIELD_CLX_INVALID", "CLX PCDT is absent.")
        length = struct.unpack_from("<I", clx, cursor + 1)[0]
        cursor += 5
        if length != 4 + 12 * len(pieces) or cursor + length != len(clx):
            raise FieldMappingError("DOC_FIELD_CLX_INVALID", "CLX descriptor count disagrees with verified pieces.")
        descriptors = cursor + 4 * (len(pieces) + 1)
        prms = [_u16(clx, descriptors + i * 8 + 6, table_name) for i in range(len(pieces))]
        pcd_flags = [_u16(clx, descriptors + i * 8, table_name) for i in range(len(pieces))]
        bte, bte_meta = pair(12)
        fcs, pns = _plc(bte, 4, config.get("maxWordFieldChpxBteRecords", 200000), "PlcBteChpx")
        result["chpxTable"] = bte_meta
        page_cache, run_cache, equation_cache, equation_sizes = {}, {}, {}, {}

        def properties(cp):
            index, piece = cp_piece(cp)
            if prms[index]:
                raise FieldMappingError("DOC_FIELD_PRM_UNSUPPORTED", "Nonzero PCD.PRM can override CHPX; identity is not inferred.",
                                        pieceIndex=index, prm=prms[index], cp=cp)
            fc = piece["offset"] + (cp - piece["cpStart"]) * piece["width"]
            bi = bisect_right(fcs, fc) - 1
            if not 0 <= bi < len(pns) or fc + piece["width"] > fcs[bi + 1]:
                raise FieldMappingError("DOC_FIELD_CHPX_INVALID", "Character is outside the live CHPX BTE ranges.", cp=cp, fc=fc)
            pn_raw = int.from_bytes(pns[bi], "little")
            pn = pn_raw & 0x3FFFFF
            if pn not in page_cache:
                if len(page_cache) >= max_pages:
                    raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "CHPX page budget exceeded.", maxPages=max_pages)
                start = pn * 512
                _need(document, start, 512, "WordDocument")
                page = document[start:start + 512]
                count = page[511]
                if not 1 <= count <= 0x65:
                    raise FieldMappingError("DOC_FIELD_CHPX_INVALID", "CHPX FKP run count is invalid.", pageNumber=pn)
                ends = struct.unpack_from(f"<{count + 1}I", page)
                if any(a >= b for a, b in zip(ends, ends[1:])) or ends[-1] > len(document):
                    raise FieldMappingError("DOC_FIELD_CHPX_INVALID", "CHPX FKP text ranges are invalid.", pageNumber=pn)
                index_end = 4 * len(ends) + count
                spans = []
                for po in sorted(set(byte * 2 for byte in page[4 * len(ends):index_end]) - {0}):
                    if po < index_end or po + 1 + page[po] > 511 or spans and po < spans[-1][1]:
                        raise FieldMappingError("DOC_FIELD_CHPX_INVALID", "CHPX property ranges overlap or exceed their FKP.", pageNumber=pn, offset=po)
                    spans.append((po, po + 1 + page[po]))
                page_cache[pn] = page, ends
            page, ends = page_cache[pn]
            ri = bisect_right(ends, fc) - 1
            if not 0 <= ri < len(ends) - 1 or fc + piece["width"] > ends[ri + 1]:
                raise FieldMappingError("DOC_FIELD_CHPX_INVALID", "Character does not fit one CHPX run.", cp=cp, fc=fc)
            key = pn, ri
            if key not in run_cache:
                index_end = 4 * len(ends) + len(ends) - 1
                po = page[4 * len(ends) + ri] * 2
                if not po or po < index_end or po + 1 + page[po] > 511:
                    raise FieldMappingError("DOC_FIELD_CHPX_INVALID", "CHPX property range is missing or overlaps its index.", pageNumber=pn, runIndex=ri)
                raw = page[po + 1:po + 1 + page[po]]
                values = _prls(raw, pn * 512 + po + 1, config.get("maxWordFieldSprmsPerRun", 128))
                run_cache[key] = dict(stream="WordDocument", pageNumber=pn, pageOffset=pn * 512,
                                      runIndex=ri, fcRange=[ends[ri], ends[ri + 1]], grpprlOffset=pn * 512 + po + 1,
                                      grpprlHex=raw.hex(), prls=values)
            evidence = dict(pieceIndex=index, cp=cp, fc=fc, width=piece["width"], pcdPrm=prms[index],
                            pcdFlags=pcd_flags[index],
                            pcdPrmOffset=clx_meta["offset"] + descriptors + index * 8 + 6,
                            bteIndex=bi, pnRaw=pn_raw, **run_cache[key])
            props = {int(p["opcode"], 16): p["value"] for p in evidence["prls"]}
            return evidence, props

        def picture_limit(key, default):
            value = config.get(key, default)
            if type(value) is not int or value <= 0:
                raise FieldMappingError("DOC_FIELD_PICTURE_CONFIG_INVALID", "Picture limits must be positive integers.", budget=key)
            return value

        def cached_picture(location):
            nonlocal picture_data, picture_total
            if location in picture_cache:
                cached = picture_cache[location]
                if isinstance(cached, FieldMappingError):
                    raise cached
                return cached
            try:
                max_data = picture_limit("maxWordPictureDataBytes", 100 * 1024**2)
                max_pictures = picture_limit("maxWordFieldPictureTotalBytes", 16 * 1024**2)
                if picture_data is None:
                    if not ole.exists("Data") or ole.get_type("Data") != 2:
                        raise FieldMappingError("DOC_FIELD_PICTURE_DATA_MISSING", "Cached picture requires a Data stream.")
                    size = ole.get_size("Data")
                    if size > max_data:
                        raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "Picture Data stream exceeds its byte budget.", stream="Data", bytes=size)
                    picture_data = ole.openstream("Data").read(size + 1)
                    if len(picture_data) != size:
                        picture_data = None
                        raise FieldMappingError("DOC_FIELD_PICTURE_DATA_INVALID", "Picture Data stream size is inconsistent.")
                _need(picture_data, location, 4, "Data")
                declared_size = struct.unpack_from("<i", picture_data, location)[0]
                if picture_total + max(0, declared_size) > max_pictures:
                    raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "Unique cached PICF bytes exceed their total budget.")
                picture_total += max(0, declared_size)
                decoded = decode_picf_png(picture_data, location, config)
                payload = decoded.pop("payload")
                inline_properties = []
                for child in decoded["shape"]["children"]:
                    if child["recType"] not in (0xF00B, 0xF122):
                        continue
                    known_blips = {value["propertyId"] for value in child.get("inlineBlipProperties", [])}
                    for index in range(child["recInstance"]):
                        at = child["offset"] + 8 + index * 6
                        property_id = struct.unpack_from("<H", picture_data, at)[0] & 0x3FFF
                        if property_id in known_blips:
                            inline_properties.append(dict(propertyId=property_id,
                                propertySource="shapePrimaryOptions" if child["recType"] == 0xF00B else "shapeTertiaryOptions1",
                                propertyRange=dict(offset=at, endExclusive=at + 6, byteLength=6)))
                primary_role = len(inline_properties) == 1 and inline_properties[0]["propertyId"] == 0x0104
                picture_cache[location] = dict(status="ready", mediaType=decoded["mediaType"],
                    sha256=decoded["sha256"], payloadBase64=b64encode(payload).decode("ascii"),
                    width=decoded["width"], height=decoded["height"], byteLength=len(payload),
                    provenance=dict(stream="Data", picLocation=location,
                        identity="source-field-cached-picture-structural-binding",
                        displayRole=dict(status="verified" if primary_role else "unverified",
                            role="primary-display-pib" if primary_role else "unresolved", properties=inline_properties), **decoded))
                picture_sizes[location] = len(json.dumps(picture_cache[location], ensure_ascii=False).encode("utf-8"))
                return picture_cache[location]
            except BinaryPictureError as error:
                mapped = FieldMappingError("DOC_FIELD_PICTURE_UNSUPPORTED" if error.reason == "unsupported" else "DOC_FIELD_PICTURE_INVALID",
                    str(error), stream="Data", offset=error.offset, reason=error.reason)
            except DocumentError as error:
                if handling_memory_exhaustion():
                    raise
                mapped = FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", str(error), stream="Data", decodeCode=error.code)
            except FieldMappingError as error:
                mapped = error
            picture_cache[location] = mapped
            raise mapped

        eq_context = None
        for entry_index, entry in enumerate(entries):
            try:
                if entry_index >= max_fields:
                    raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "Field count budget exceeded; this field keeps its structure without a binding.",
                                            maxFields=max_fields)
                if entry["beginCp"] >= proved_chars:
                    raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "Field begins after the verified main-story field-control scan prefix.",
                                            scanPrefixCharacters=proved_chars)
                if entry['fieldType'] == 49:
                    from .word_binary_eq import EqSourceContext, populate_eq_instruction
                    if eq_context is None:
                        eq_context = EqSourceContext(document, table, parsed, config)
                    populate_eq_instruction(entry, eq_context, entries, config)
                    returned_bytes += len(json.dumps(entry, ensure_ascii=False).encode('utf-8'))
                    if returned_bytes > max_returned:
                        raise FieldMappingError('DOC_FIELD_BUDGET_EXCEEDED', 'EQ instruction evidence exceeds its result-byte budget.')
                    continue
                is_picture = entry["fieldType"] == 35
                if is_picture:
                    entry.update(sourceKind="cached-picture", fieldTypeName="QUOTE")
                if entry["fieldType"] not in _OLE_TYPES and not is_picture:
                    raise FieldMappingError("DOC_FIELD_TYPE_UNSUPPORTED", "Field type has no verified OLE-object identity rule.", fieldType=entry["fieldType"])
                if entry["separatorCp"] is None:
                    raise FieldMappingError("DOC_FIELD_NO_RESULT", "OLE field has no saved-result separator.")
                if entry["depth"] or entry["containsNestedField"] or entry["endFlags"] & (2 | 0x20 | 0x40):
                    raise FieldMappingError("DOC_FIELD_UNSAFE_FLAGS", "Nested, zombie or private field is not bound.", endFlags=entry["endFlags"])
                lo, _ = cp_piece(entry["beginCp"])
                hi, _ = cp_piece(entry["endCp"])
                for pi in range(lo, hi + 1):
                    work += 1
                    if work > max_work:
                        raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "Field piece-visit budget exceeded.")
                    if prms[pi]:
                        raise FieldMappingError("DOC_FIELD_PRM_UNSUPPORTED", "Field overlaps unsupported PCD.PRM.", pieceIndex=pi, prm=prms[pi])
                    if pcd_flags[pi] & 4:
                        raise FieldMappingError("DOC_FIELD_PCD_INVALID", "PCD.fDirty must be zero.", pieceIndex=pi)
                for cp in range(entry["beginCp"] + 1, entry["endCp"]):
                    if code_at(cp) in (0x13, 0x14, 0x15) and cp not in listed_controls:
                        raise FieldMappingError("DOC_FIELD_CONTROL_UNLISTED", "Field range contains an unlisted field control.", cp=cp)
                controls = {}
                for name in ("beginCp", "separatorCp", "endCp"):
                    evidence, props = properties(entry[name])
                    controls[name] = evidence
                    if props.get(0x0855) != 1:
                        raise FieldMappingError("DOC_FIELD_SPEC_UNVERIFIED", "Field control has no direct sprmCFSpec=1.", cp=entry[name])
                    if name == "separatorCp":
                        separator, separator_props = evidence, props
                entry["provenance"]["controls"] = controls
                if is_picture:
                    if entry["separatorCp"] - entry["beginCp"] - 1 > picture_limit("maxWordFieldPictureInstructionCharacters", 4096):
                        raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "QUOTE instruction evidence exceeds its character budget.")
                    instruction = "".join(chr(code_at(cp)) for cp in range(entry["beginCp"] + 1, entry["separatorCp"]))
                    entry["instructionEvidence"] = dict(text=instruction,
                        cpRange=[entry["beginCp"] + 1, entry["separatorCp"]],
                        role="stored-instruction-not-evaluated", semanticInterpretation="none")
                    if not instruction.strip().split() or instruction.strip().split()[0].upper() != "QUOTE":
                        raise FieldMappingError("DOC_FIELD_PICTURE_INSTRUCTION_UNSUPPORTED", "Field 35 has no verified QUOTE keyword.")
                    start, stop = entry["cachedResultCpRange"]
                    if stop != start + 1 or code_at(start) != 1:
                        raise FieldMappingError("DOC_FIELD_PICTURE_RESULT_UNSUPPORTED", "QUOTE cached picture result must be exactly one U+0001.")
                    character, props = properties(start)
                    entry["provenance"]["cachedPictureCharacter"] = character
                    if character["fcRange"] != [character["fc"], character["fc"] + character["width"]]:
                        raise FieldMappingError("DOC_FIELD_PICTURE_NOT_ISOLATED", "Cached picture character must be the sole character of its CHPX run.")
                    if props.get(0x0855) != 1 or 0x6A03 not in props or props[0x6A03] < 0:
                        raise FieldMappingError("DOC_FIELD_PICTURE_IDENTITY_UNVERIFIED", "Cached picture lacks direct CFSpec=1 and a nonnegative CPicLocation.")
                    if any(props.get(opcode, 0) != 0 for opcode in (0x0806, 0x080A, 0x0856)):
                        raise FieldMappingError("DOC_FIELD_PICTURE_IDENTITY_UNVERIFIED", "Binary-data or OLE-object flags exclude the cached PNG profile.")
                    asset = cached_picture(props[0x6A03])
                    output_size = picture_sizes[props[0x6A03]]
                    if picture_returned + output_size > picture_limit("maxWordFieldPictureResultBytes", 32 * 1024**2):
                        raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "Per-field cached picture output exceeds its result-byte budget.")
                    picture_returned += output_size
                    entry["picture"] = deepcopy(asset)
                    if asset["provenance"]["displayRole"]["status"] != "verified":
                        raise FieldMappingError("DOC_FIELD_PICTURE_ROLE_UNVERIFIED", "PICF asset is not proved to be the sole inline pib display picture.")
                    entry["mappingStatus"] = "mapped"
                    entry["provenance"]["identity"] = "source-field-cached-picture-structural-binding"
                    entry["provenance"]["directViewModifiers"] = [dict(p, meaning=_VIEW[int(p["opcode"], 16)]) for p in character["prls"] if int(p["opcode"], 16) in _VIEW]
                    continue
                if separator["fcRange"] != [separator["fc"], separator["fc"] + separator["width"]]:
                    raise FieldMappingError("DOC_FIELD_SEPARATOR_NOT_ISOLATED", "OLE separator is not the sole character of its identity run.")
                if any(separator_props.get(opcode) != 1 for opcode in (0x080A, 0x0855, 0x0856)) or 0x6A03 not in separator_props:
                    raise FieldMappingError("DOC_FIELD_IDENTITY_UNVERIFIED", "Separator lacks explicit consistent OLE identity properties.")
                storage = f"ObjectPool/_{separator_props[0x6A03]}"
                if not ole.exists(storage) or ole.get_type(storage) != 1:
                    raise FieldMappingError("DOC_FIELD_STORAGE_MISSING", "Referenced ObjectPool storage is absent.", storagePath=storage)
                entry.update(mappingStatus="mapped", storagePath=storage)
                entry["provenance"]["identity"] = "source-field-structural-binding"
                entry["provenance"]["directViewModifiers"] = [dict(p, meaning=_VIEW[int(p["opcode"], 16)]) for p in separator["prls"] if int(p["opcode"], 16) in _VIEW]
                if not decode_equations:
                    continue
                stream_path = storage + "/Equation Native"
                if stream_path not in equation_cache:
                    if not ole.exists(stream_path) or ole.get_type(stream_path) != 2:
                        raise FieldMappingError("DOC_FIELD_EQUATION_STREAM_MISSING", "Bound storage has no Equation Native stream.", storagePath=storage)
                    size = ole.get_size(stream_path)
                    if size > max_stream or total_bytes + size > max_total:
                        raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "Equation Native stream exceeds its byte budget.", stream=stream_path, bytes=size)
                    total_bytes += size
                    stream = ole.openstream(stream_path).read(size + 1)
                    if len(stream) != size:
                        raise FieldMappingError("DOC_FIELD_STREAM_INVALID", "Equation Native stream size changed or is inconsistent.", stream=stream_path)
                    try:
                        decoded = decode_equation_native_stream(stream)
                    except MtefError as error:
                        raise FieldMappingError("DOC_FIELD_EQUATION_DECODE_FAILED", str(error), stream=stream_path,
                                                decodeCode=error.code, offset=getattr(error, "stream_offset", error.offset)) from error
                    equation_cache[stream_path] = dict(stream=stream_path, streamBytes=size, streamSha256=sha256(stream).hexdigest(), **decoded)
                    equation_sizes[stream_path] = len(json.dumps(equation_cache[stream_path], ensure_ascii=False).encode("utf-8"))
                if returned_bytes + equation_sizes[stream_path] > max_returned:
                    raise FieldMappingError("DOC_FIELD_BUDGET_EXCEEDED", "Per-field decoded equation output exceeds its result-byte budget.")
                returned_bytes += equation_sizes[stream_path]
                entry["equation"] = deepcopy(equation_cache[stream_path])
            except FieldMappingError as error:
                if entry.get('sourceKind') == 'eq-instruction':
                    entry.update(mappingStatus='unmapped', equation=None)
                    if error.code == 'DOC_FIELD_BUDGET_EXCEEDED':
                        for key in ('instructionEvidence', 'instructionRuns', 'eqVisibilityEvidence'):
                            entry.pop(key, None)
                issue(error, entry)
            except (OSError, ValueError, struct.error) as error:
                if handling_memory_exhaustion():
                    raise
                from .word_binary_styles import VisibilityUnknown
                if isinstance(error, VisibilityUnknown):
                    entry.update(sourceKind='eq-instruction', fieldTypeName='EQ', mappingStatus='unmapped', equation=None)
                    issue(FieldMappingError(error.code, str(error), **error.details), entry)
                else:
                    code = "DOC_FIELD_PICTURE_DATA_INVALID" if entry.get("sourceKind") == "cached-picture" else "DOC_FIELD_STORAGE_INVALID"
                    issue(FieldMappingError(code, "Referenced source object stream cannot be read safely.", reason=type(error).__name__), entry)
    except FieldMappingError as error:
        issue(error)
        for entry in entries:
            entry["mappingStatus"] = "unmapped"
            entry["storagePath"] = entry["equation"] = entry["picture"] = None
            entry["diagnostics"].append(dict(code=error.code, message=str(error), details=error.details))
    for entry in entries:
        entry["mapping"] = dict(status=entry["mappingStatus"], method=result["mappingMethod"])
    return result
