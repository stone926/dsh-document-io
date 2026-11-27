from bisect import bisect_right
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import re
import struct

from .word_binary import read_pieces, BinaryTextError
from .word_binary_fields import read_equation_fields, DEFAULT_MAX_BINARY_FIELDS
from .word_binary_styles import apply_field_visibility
from .word_mtef import decode_equation_native_stream, MtefError
from .errors import DocumentError
from .exhaustion import handling_memory_exhaustion


_FREE, _END, _FAT, _NONE, _DIFSECT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF, 0xFFFFFFFC
_SIGNATURE = bytes.fromhex("d0cf11e0a1b11ae1")
_HASH = re.compile(r"[a-f0-9]{64}\Z")
DEFAULT_MAX_BOOKMARK_EQUATION_TOTAL_BYTES = 128 * 1024**2
MAX_CANDIDATE_DIAGNOSTICS = 64
_SIMPLE_UPPERCASE_WITH_FULL_EXPANSION = {
    **{unit: unit + 8 for start in (0x1F80, 0x1F90, 0x1FA0) for unit in range(start, start + 8)},
    0x1FB3: 0x1FBC,
    0x1FC3: 0x1FCC,
    0x1FF3: 0x1FFC,
}
SPECIFICATIONS = {
    "CFBHeader": "https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/05060311-bfce-4b12-874d-71fd4ce63aea",
    "CFBStreams": "https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/b089deda-be20-4b4a-aad5-fbe68bb19672",
    "CFBDirectory": "https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/a94d7445-c4be-49cd-b6b9-2f4abc663817",
    "CFBDirectoryComparison": "https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/d30e462c-5f8a-435b-9c4c-cc0b9ea89956",
    "SttbfBkmk": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/a65c98b7-8ca6-4220-9850-51703696f3ee",
    "PlcfBkf": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/82702014-0081-40af-8d4e-421db135f3ff",
    "PlcfBkl": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/1c65c62e-2c88-4a85-8207-c7ec735fa7d8",
    "FBKF": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/4dfad7b0-37bb-443a-8933-3bb79d2c5994",
    "BKC": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/b59cbd01-2391-4b70-994c-b58104d3f4c0",
    "PlcPcd": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/1caae71f-35c4-49d7-adf0-af5fc766331c",
    "Selection": "https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/8d8fece5-bdbc-4258-8457-916540075e3f",
}


class BookmarkPreparationUnavailable(ValueError):
    def __init__(self, code, message, **details):
        super().__init__(message)
        self.code, self.details = code, details


def _reject(code, message, **details):
    raise BookmarkPreparationUnavailable(code, message, **details)


def _need(data, offset, count):
    if offset < 0 or count < 0 or offset + count > len(data):
        _reject("DOC_BOOKMARK_RANGE_INVALID", "Preparation structure is outside its stream.", offset=offset, byteLength=count)


def _u16(data, offset):
    _need(data, offset, 2)
    return struct.unpack_from("<H", data, offset)[0]


def _u32(data, offset):
    _need(data, offset, 4)
    return struct.unpack_from("<I", data, offset)[0]


def _read_bounded(path, limit):
    with path.open("rb") as handle:
        value = handle.read(limit + 1)
    if len(value) > limit:
        _reject("DOC_BOOKMARK_BUDGET_EXCEEDED", "Original DOC exceeds its preparation input-byte budget.")
    return value


def _cfb_name_key(name):
    raw = name.encode("utf-16le")
    units = struct.unpack(f"<{len(raw) // 2}H", raw)
    upper_units = []
    for unit in units:
        if 0xD800 <= unit <= 0xDFFF:
            upper_units.append(unit)
            continue
        upper = chr(unit).upper()
        if len(upper) == 1 and ord(upper) <= 0xFFFF:
            upper_units.append(ord(upper))
        else:
            upper_units.append(_SIMPLE_UPPERCASE_WITH_FULL_EXPANSION.get(unit, unit))
    return len(units), tuple(upper_units)


class _Cfb:
    def __init__(self, data, config):
        self.data, self.config = data, config
        if len(data) < 512 or len(data) % 512 or data[:8] != _SIGNATURE:
            _reject("DOC_BOOKMARK_CFB_UNSUPPORTED", "Preparation requires a complete sector-aligned CFB container.")
        if data[8:24] != b"\0" * 16 or _u16(data, 26) != 3 or _u16(data, 28) != 0xFFFE or _u16(data, 30) != 9 or _u16(data, 32) != 6 or data[34:40] != b"\0" * 6 or _u32(data, 40) or _u32(data, 56) != 4096:
            _reject("DOC_BOOKMARK_CFB_UNSUPPORTED", "Only verified CFB v3 sector and mini-stream headers are supported.")
        self.sectors = len(data) // 512 - 1
        if self.sectors > config.get("maxWordBookmarkSectors", 200000):
            _reject("DOC_BOOKMARK_BUDGET_EXCEEDED", "CFB sector count exceeds its budget.")
        fat_count = _u32(data, 44)
        difat_start, difat_count = _u32(data, 68), _u32(data, 72)
        if not fat_count or fat_count > self.sectors or difat_count > self.sectors or (difat_count == 0) != (difat_start == _END):
            _reject("DOC_BOOKMARK_CFB_INVALID", "CFB allocation table counts or DIFAT start are invalid.")
        self.difat_sectors, difat_slots, cursor = [], [], difat_start
        while cursor != _END:
            if len(self.difat_sectors) >= difat_count or cursor >= self.sectors or cursor in self.difat_sectors:
                _reject("DOC_BOOKMARK_CFB_INVALID", "CFB DIFAT chain aliases, cycles or exceeds its declared length.")
            values = struct.unpack("<128I", self.sector(cursor))
            self.difat_sectors.append(cursor)
            if len(difat_slots) < max(0, fat_count - 109):
                difat_slots.extend(values[:min(127, max(0, fat_count - 109) - len(difat_slots))])
            cursor = values[127]
        if len(self.difat_sectors) != difat_count:
            _reject("DOC_BOOKMARK_CFB_INVALID", "CFB DIFAT chain is shorter than its declared count.")
        difat = struct.unpack_from("<109I", data, 76)
        listed = [*difat, *difat_slots]
        self.fat_sectors = listed[:fat_count]
        if (len(self.fat_sectors) != fat_count or any(s == _FREE for s in self.fat_sectors)
                or any(s != _FREE for s in listed[fat_count:]) or len(set(self.fat_sectors)) != fat_count
                or any(s >= self.sectors for s in self.fat_sectors) or set(self.fat_sectors) & set(self.difat_sectors)):
            _reject("DOC_BOOKMARK_CFB_INVALID", "CFB DIFAT entries are invalid or ambiguous.")
        self.fat = list(struct.unpack(f"<{128 * fat_count}I", b"".join(self.sector(s) for s in self.fat_sectors)))
        if len(self.fat) < self.sectors or any(self.fat[s] != _FAT for s in self.fat_sectors):
            _reject("DOC_BOOKMARK_CFB_INVALID", "CFB FAT does not cover its file or identify its FAT sectors.")
        if any(self.fat[s] != _DIFSECT for s in self.difat_sectors):
            _reject("DOC_BOOKMARK_CFB_INVALID", "CFB DIFAT sectors are not marked as allocation tables.")
        self.owners = {s: "FAT" for s in self.fat_sectors}
        self.owners.update({s: "DIFAT" for s in self.difat_sectors})
        self.directory_chain = self.chain(_u32(data, 48), "directory")
        if len(self.directory_chain) * 4 > config.get("maxWordBookmarkDirectoryEntries", 20000):
            _reject("DOC_BOOKMARK_BUDGET_EXCEEDED", "CFB directory exceeds its entry budget.")
        directory = b"".join(self.sector(s) for s in self.directory_chain)
        self.entries = []
        for sid in range(len(directory) // 128):
            raw = directory[sid * 128:(sid + 1) * 128]
            kind = raw[66]
            if not kind:
                self.entries.append(None)
                continue
            if kind not in (1, 2, 5) or raw[67] not in (0, 1):
                _reject("DOC_BOOKMARK_CFB_INVALID", "Directory object type or color is invalid.", directoryId=sid)
            length = _u16(raw, 64)
            if not 4 <= length <= 64 or length % 2 or raw[length - 2:length] != b"\0\0":
                _reject("DOC_BOOKMARK_CFB_INVALID", "Directory name has invalid bounds.", directoryId=sid)
            try:
                name = raw[:length - 2].decode("utf-16le")
            except UnicodeDecodeError:
                _reject("DOC_BOOKMARK_CFB_INVALID", "Directory name has malformed UTF-16.", directoryId=sid)
            if any(c in name for c in ("\0", "/", "\\", ":", "!")):
                _reject("DOC_BOOKMARK_CFB_UNSUPPORTED", "Directory name cannot be addressed unambiguously.", directoryId=sid)
            self.entries.append(dict(id=sid, kind=kind, name=name, nameKey=_cfb_name_key(name), color=raw[67], left=_u32(raw, 68), right=_u32(raw, 72),
                                     child=_u32(raw, 76), start=_u32(raw, 116), size=_u32(raw, 120), raw=raw))
        if not self.entries or self.entries[0] is None or self.entries[0]["kind"] != 5 or any(e and e["kind"] == 5 for e in self.entries[1:]):
            _reject("DOC_BOOKMARK_CFB_INVALID", "CFB root directory is missing or duplicated.")
        root = self.entries[0]
        if root["left"] != _NONE or root["right"] != _NONE:
            _reject("DOC_BOOKMARK_CFB_INVALID", "Root directory has sibling pointers.")
        self.paths, self.keyed_paths, visited = {}, {}, {0}
        stack, path_chars = [(root["child"], (), (), 0, None, None, False)], 0
        while stack:
            sid, prefix, prefix_keys, depth, lower, upper, parent_red = stack.pop()
            if sid == _NONE:
                continue
            if depth > config.get("maxWordBookmarkDirectoryDepth", 256) or not 0 < sid < len(self.entries) or sid in visited or self.entries[sid] is None:
                _reject("DOC_BOOKMARK_CFB_INVALID", "Directory tree cycles, aliases or exceeds its bounds.", directoryId=sid)
            visited.add(sid)
            entry = self.entries[sid]
            key = entry["nameKey"]
            if (lower is not None and key <= lower) or (upper is not None and key >= upper):
                _reject("DOC_BOOKMARK_CFB_DIRECTORY_ORDER", "Sibling directory names are duplicated or violate their full binary-search-tree bounds.", directoryId=sid)
            if parent_red and entry["color"] == 0:
                _reject("DOC_BOOKMARK_CFB_DIRECTORY_COLOR", "Sibling directory tree has consecutive red nodes.", directoryId=sid)
            path = "/".join((*prefix, entry["name"]))
            path_chars += len(path)
            if path_chars > config.get("maxWordBookmarkPathCharacters", 1_000_000):
                _reject("DOC_BOOKMARK_BUDGET_EXCEEDED", "CFB directory paths exceed their character budget.")
            path_key = (*prefix_keys, key)
            if path_key in self.keyed_paths:
                _reject("DOC_BOOKMARK_CFB_DIRECTORY_ORDER", "Directory paths are not unique under MS-CFB name comparison.")
            self.paths[path], self.keyed_paths[path_key] = entry, path
            red = entry["color"] == 0
            stack.extend(((entry["right"], prefix, prefix_keys, depth + 1, key, upper, red),
                          (entry["left"], prefix, prefix_keys, depth + 1, lower, key, red)))
            if entry["kind"] == 1:
                stack.append((entry["child"], (*prefix, entry["name"]), path_key, depth + 1, None, None, False))
            elif entry["child"] != _NONE:
                _reject("DOC_BOOKMARK_CFB_INVALID", "A stream directory entry has children.", directoryId=sid)
        if visited != {i for i, e in enumerate(self.entries) if e is not None}:
            _reject("DOC_BOOKMARK_CFB_INVALID", "Allocated directory entries are unreachable.")
        mini_count = _u32(data, 64)
        mini_chain = self.chain(_u32(data, 60), "miniFAT", expected=mini_count)
        mini_raw = b"".join(self.sector(s) for s in mini_chain)
        self.mini_fat = list(struct.unpack(f"<{len(mini_raw) // 4}I", mini_raw))
        root_chain = self.chain(root["start"], "root-mini-stream", expected=(root["size"] + 511) // 512)
        self.mini_stream = b"".join(self.sector(s) for s in root_chain)[:root["size"]]
        if len(self.mini_stream) % 64:
            _reject("DOC_BOOKMARK_CFB_UNSUPPORTED", "Root mini stream does not contain complete mini sectors.")
        self.mini_owners, self.streams = {}, {}
        total = 0
        for path, entry in self.paths.items():
            if entry["kind"] != 2:
                continue
            size = entry["size"]
            total += size
            if size > config.get("maxWordBookmarkStreamBytes", 64 * 1024**2) or total > config.get("maxUncompressedBytes", 256 * 1024**2):
                _reject("DOC_BOOKMARK_BUDGET_EXCEEDED", "CFB streams exceed their byte budget.")
            if size >= 4096:
                entry["chain"] = self.chain(entry["start"], path, expected=(size + 511) // 512)
                entry["regular"] = True
                payload = b"".join(self.sector(s) for s in entry["chain"])[:size]
            else:
                entry["regular"] = False
                mini = self.mini_chain(entry["start"], path, (size + 63) // 64)
                payload = b"".join(self.mini_stream[s * 64:(s + 1) * 64] for s in mini)[:size]
            self.streams[path] = payload
        if any(self.fat[i] != _FREE for i in range(len(self.fat)) if i not in self.owners):
            _reject("DOC_BOOKMARK_CFB_INVALID", "FAT contains orphaned or out-of-file allocated sectors.")
        if any(self.mini_fat[i] != _FREE for i in range(len(self.mini_fat)) if i not in self.mini_owners):
            _reject("DOC_BOOKMARK_CFB_INVALID", "MiniFAT contains orphaned allocations.")

    def sector(self, number):
        if not 0 <= number < self.sectors:
            _reject("DOC_BOOKMARK_CFB_INVALID", "CFB sector is outside the file.", sector=number)
        return self.data[(number + 1) * 512:(number + 2) * 512]

    def chain(self, first, owner, expected=None):
        result, sector = [], first
        while sector != _END:
            if sector >= self.sectors or sector in self.owners or len(result) >= self.config.get("maxWordBookmarkChainSectors", 200000):
                _reject("DOC_BOOKMARK_CFB_INVALID", "CFB sector chain aliases, cycles or exceeds bounds.", owner=owner, sector=sector)
            self.owners[sector] = owner
            result.append(sector)
            sector = self.fat[sector]
        if expected is not None and len(result) != expected:
            _reject("DOC_BOOKMARK_CFB_UNSUPPORTED", "CFB chain length is not the exact supported stream allocation.", owner=owner, expected=expected, actual=len(result))
        return result

    def mini_chain(self, first, owner, expected):
        result, sector = [], first
        while sector != _END:
            if sector >= len(self.mini_fat) or sector >= len(self.mini_stream) // 64 or sector in self.mini_owners or len(result) >= expected:
                _reject("DOC_BOOKMARK_CFB_INVALID", "CFB mini-sector chain aliases, cycles or exceeds bounds.", owner=owner, sector=sector)
            self.mini_owners[sector] = owner
            result.append(sector)
            sector = self.mini_fat[sector]
        if len(result) != expected:
            _reject("DOC_BOOKMARK_CFB_INVALID", "CFB mini stream chain length disagrees with its size.", owner=owner)
        return result

    def path(self, name):
        return self.keyed_paths.get(tuple(_cfb_name_key(part) for part in name.split("/")))

    def exists(self, name):
        return self.path(name) is not None

    def get_type(self, name):
        path = self.path(name)
        return self.paths[path]["kind"] if path else 0

    def get_size(self, name):
        path = self.path(name)
        if path not in self.streams:
            _reject("DOC_BOOKMARK_STREAM_MISSING", "Required CFB stream is absent.", stream=name)
        return len(self.streams[path])

    def openstream(self, name):
        path = self.path(name)
        if path not in self.streams:
            _reject("DOC_BOOKMARK_STREAM_MISSING", "Required CFB stream is absent.", stream=name)
        return BytesIO(self.streams[path])

    def extend_table(self, table_path, appendix, word_path, changes, config):
        entry = self.paths[table_path]
        word_entry = self.paths[word_path]
        if not entry.get("regular") or not word_entry.get("regular"):
            _reject("DOC_BOOKMARK_CFB_UNSUPPORTED", "WordDocument and Table must be regular CFB streams.")
        new_size = entry["size"] + len(appendix)
        chain = list(entry["chain"])
        additional = max(0, (new_size + 511) // 512 - len(chain))
        if additional > config.get("maxWordBookmarkAppendSectors", 4096):
            _reject("DOC_BOOKMARK_FAT_CAPACITY", "Table expansion exceeds its sector budget.", additionalSectors=additional)
        grown = self.sectors + additional
        existing_fat, existing_difat = len(self.fat_sectors), len(self.difat_sectors)
        fat_count, difat_count = existing_fat, existing_difat
        while True:
            total = grown + (fat_count - existing_fat) + (difat_count - existing_difat)
            required_fat = -(-total // 128)
            required_difat = 0 if required_fat <= 109 else -(-(required_fat - 109) // 127)
            if required_fat <= fat_count and required_difat <= difat_count:
                break
            fat_count, difat_count = max(fat_count, required_fat), max(difat_count, required_difat)
        total = grown + (fat_count - existing_fat) + (difat_count - existing_difat)
        data_ids = list(range(self.sectors, grown))
        fat_ids = [*self.fat_sectors, *range(grown, grown + (fat_count - existing_fat))]
        difat_ids = [*self.difat_sectors, *range(grown + (fat_count - existing_fat), total)]
        appended = [*data_ids, *fat_ids[existing_fat:], *difat_ids[existing_difat:]]
        if total > config.get("maxWordBookmarkSectors", 200000):
            _reject("DOC_BOOKMARK_BUDGET_EXCEEDED", "Prepared CFB sector count exceeds its budget.", sectorCount=total)
        if len(self.data) + (total - self.sectors) * 512 > config.get("maxWordBookmarkPreparedBytes", config.get("maxInputBytes", 100 * 1024**2)):
            _reject("DOC_BOOKMARK_BUDGET_EXCEEDED", "Prepared CFB exceeds its output-byte budget.")
        if any(s < len(self.fat) and self.fat[s] != _FREE for s in appended):
            _reject("DOC_BOOKMARK_CFB_INVALID", "Append sectors are not free in existing FAT capacity.")
        output = bytearray(self.data)
        output.extend(b"\0" * ((total - self.sectors) * 512))
        for sector in fat_ids[existing_fat:]:
            struct.pack_into("<128I", output, (sector + 1) * 512, *([_FREE] * 128))
        fat_changes = {}
        if additional:
            fat_changes[chain[-1]] = data_ids[0]
            fat_changes.update({s: data_ids[i + 1] if i + 1 < len(data_ids) else _END for i, s in enumerate(data_ids)})
            chain.extend(data_ids)
        fat_changes.update({s: _FAT for s in fat_ids[existing_fat:]})
        fat_changes.update({s: _DIFSECT for s in difat_ids[existing_difat:]})
        for sector, value in fat_changes.items():
            physical = (fat_ids[sector // 128] + 1) * 512 + (sector % 128) * 4
            struct.pack_into("<I", output, physical, value)
        struct.pack_into("<109I", output, 76, *fat_ids[:109], *([_FREE] * (109 - min(109, len(fat_ids)))))
        struct.pack_into("<I", output, 44, len(fat_ids))
        struct.pack_into("<I", output, 68, difat_ids[0] if difat_ids else _END)
        struct.pack_into("<I", output, 72, len(difat_ids))
        for index, sector in enumerate(difat_ids):
            slots = fat_ids[109 + 127 * index:109 + 127 * (index + 1)]
            values = [*slots, *([_FREE] * (127 - len(slots))), difat_ids[index + 1] if index + 1 < len(difat_ids) else _END]
            struct.pack_into("<128I", output, (sector + 1) * 512, *values)
        self.write_range(output, chain, entry["size"], appendix)
        self.write_range(output, self.directory_chain, entry["id"] * 128 + 120, struct.pack("<Q", new_size))
        for offset, payload in changes:
            self.write_range(output, word_entry["chain"], offset, payload)
        return bytes(output), additional, (len(fat_ids) - existing_fat, len(difat_ids) - existing_difat)

    @staticmethod
    def write_range(output, chain, offset, payload):
        if offset < 0 or offset + len(payload) > len(chain) * 512:
            _reject("DOC_BOOKMARK_WRITE_INVALID", "Prepared stream write exceeds its allocated chain.")
        cursor = 0
        while cursor < len(payload):
            index, intra = divmod(offset + cursor, 512)
            size = min(512 - intra, len(payload) - cursor)
            physical = (chain[index] + 1) * 512 + intra
            output[physical:physical + size] = payload[cursor:cursor + size]
            cursor += size


def _fib_pairs(document):
    cursor = 34 + _u16(document, 32) * 2
    cursor += 2 + _u16(document, cursor) * 4
    count = _u16(document, cursor)
    if count <= 33:
        _reject("DOC_BOOKMARK_FIB_INVALID", "DOC has no complete bookmark and CLX FIB pairs.")
    base = cursor + 2
    _need(document, base, count * 8)
    return base


def _bookmarks(document, table, parsed, config):
    base = _fib_pairs(document)
    parts = []
    for index in (21, 22, 23):
        start, size = struct.unpack_from("<II", document, base + index * 8)
        if size:
            _need(table, start, size)
        parts.append(table[start:start + size] if size else b"")
    lengths = list(parsed["storyLengths"].values())
    if parsed["storyLengths"].get("reserved"):
        _reject("DOC_BOOKMARK_STORY_BOUNDS", "Reserved FIB story extent must be zero.")
    expected_total = sum(lengths) + bool(any(lengths[1:]))
    if parsed["totalChars"] != expected_total or parsed["totalChars"] >= 0x7FFFFFFE:
        _reject("DOC_BOOKMARK_STORY_BOUNDS", "CLX and FIB document-part extents do not agree.")
    sentinel = parsed["totalChars"] + 1
    if not any(parts):
        return [], sentinel, base
    if not all(parts):
        _reject("DOC_BOOKMARK_TABLE_UNSUPPORTED", "Bookmark names/start/end tables must all be present.")
    names_raw, starts_raw, ends_raw = parts
    if _u16(names_raw, 0) != 0xFFFF or _u16(names_raw, 4) != 0:
        _reject("DOC_BOOKMARK_TABLE_UNSUPPORTED", "Only extended Unicode bookmark names without extra data are supported.")
    count = _u16(names_raw, 2)
    if count > min(0x3FFB, config.get("maxWordBookmarks", 16000)):
        _reject("DOC_BOOKMARK_BUDGET_EXCEEDED", "Bookmark count exceeds its supported budget.")
    if len(starts_raw) != 8 * count + 4 or len(ends_raw) != 4 * count + 4:
        _reject("DOC_BOOKMARK_TABLE_INVALID", "Bookmark PLC counts disagree with the name table.")
    starts = struct.unpack_from(f"<{count + 1}I", starts_raw)
    ends = struct.unpack_from(f"<{count + 1}I", ends_raw)
    if starts[-1] != sentinel or ends[-1] != sentinel or any(a > b for values in (starts, ends) for a, b in zip(values, values[1:])) or any(cp >= sentinel for cp in (*starts[:-1], *ends[:-1])):
        _reject("DOC_BOOKMARK_TABLE_INVALID", "Bookmark coordinates or document-part sentinels are invalid.")
    records, names, indexes, cursor = [], set(), set(), 6
    for i in range(count):
        length = _u16(names_raw, cursor)
        cursor += 2
        if not 1 <= length <= 39:
            _reject("DOC_BOOKMARK_TABLE_UNSUPPORTED", "Bookmark name length is outside the supported 1..39 UTF-16-unit profile.")
        _need(names_raw, cursor, length * 2)
        try:
            name = names_raw[cursor:cursor + length * 2].decode("utf-16le")
        except UnicodeDecodeError:
            _reject("DOC_BOOKMARK_TABLE_INVALID", "Bookmark name contains malformed UTF-16.")
        cursor += length * 2
        if "\0" in name or name.casefold() in names:
            _reject("DOC_BOOKMARK_TABLE_INVALID", "Bookmark names contain NUL or are ambiguous.")
        names.add(name.casefold())
        ibkl, flags = struct.unpack_from("<HH", starts_raw, 4 * (count + 1) + i * 4)
        if ibkl >= count or ibkl in indexes or flags & 0x80 or flags & 0x8000:
            _reject("DOC_BOOKMARK_TABLE_UNSUPPORTED", "Bookmark end indexes, public or column flags are unsupported.")
        indexes.add(ibkl)
        if starts[i] > ends[ibkl]:
            _reject("DOC_BOOKMARK_TABLE_INVALID", "Bookmark end precedes its start.")
        records.append(dict(name=name, beginCp=starts[i], endCpExclusive=ends[ibkl], flags=flags, oldEndOrder=ibkl))
    if cursor != len(names_raw):
        _reject("DOC_BOOKMARK_TABLE_INVALID", "Bookmark name table has unexplained trailing data.")
    return records, sentinel, base


def _encode_bookmarks(old, added, sentinel):
    starts = sorted([*old, *added], key=lambda r: r["beginCp"])
    ends = sorted([*sorted(old, key=lambda r: r["oldEndOrder"]), *added], key=lambda r: r["endCpExclusive"])
    end_indexes = {id(record): i for i, record in enumerate(ends)}
    names = struct.pack("<HHH", 0xFFFF, len(starts), 0)
    names += b"".join(struct.pack("<H", len(r["name"].encode("utf-16le")) // 2) + r["name"].encode("utf-16le") for r in starts)
    bkf = struct.pack(f"<{len(starts) + 1}I", *[r["beginCp"] for r in starts], sentinel)
    bkf += b"".join(struct.pack("<HH", end_indexes[id(r)], r["flags"]) for r in starts)
    bkl = struct.pack(f"<{len(ends) + 1}I", *[r["endCpExclusive"] for r in ends], sentinel)
    return names, bkf, bkl


def _code_at(document, pieces, starts, cp):
    index = bisect_right(starts, cp) - 1
    if index < 0 or cp >= pieces[index]["cpEnd"]:
        _reject("DOC_BOOKMARK_FIELD_INVALID", "Candidate CP is outside live text pieces.", cp=cp)
    piece = pieces[index]
    offset = piece["offset"] + (cp - piece["cpStart"]) * piece["width"]
    return int.from_bytes(document[offset:offset + piece["width"]], "little")


def _eligible(cfb, document, table, parsed, fields, original_hash, config):
    max_candidates = config.get("maxWordBookmarkFieldCandidates", DEFAULT_MAX_BINARY_FIELDS)
    diagnostics, degraded, degraded_reasons = [], 0, {}
    accounting = dict(candidateLimit=max_candidates, suppliedFieldCount=len(fields), candidateCount=0,
                      consideredCandidateCount=0, omittedCandidateCount=0, degradedCandidateCount=0,
                      degradedEquationTotalBytes=0, rejectedEquationStreamCandidateCount=0, knownLosses=[])

    def degrade(field, code, message, details):
        nonlocal degraded
        degraded += 1
        degraded_reasons[code] = degraded_reasons.get(code, 0) + 1
        accounting["degradedCandidateCount"] = degraded
        if len(diagnostics) < MAX_CANDIDATE_DIAGNOSTICS:
            diagnostics.append(dict(code=code, message=message,
                details=dict(fieldSourceId=field.get("sourceId"), beginCp=field.get("beginCp"), **details)))

    def admission_details(current):
        evidence = current.get("visibilityEvidence") or {}
        return dict(mappingStatus=current.get("mappingStatus"), currentViewAdmission=current.get("currentViewAdmission"),
                    visibilityDiagnostics=[detail.get("code") for detail in evidence.get("diagnostics", [])][:4])

    candidates = []
    for field in fields:
        if field.get('sourceKind') == 'cached-picture':
            picture = field.get('picture') or {}
            role = picture.get('provenance', {}).get('displayRole', {})
            if (field.get('mappingStatus') == 'mapped' and field.get('currentViewAdmission') == 'accepted'
                    and not field.get('diagnostics') and field.get('depth') == 0
                    and picture.get('status') == 'ready' and role.get('status') == 'verified'
                    and role.get('role') == 'primary-display-pib'):
                candidates.append(field)
            continue
        equation = field.get("equation")
        if not isinstance(equation, dict):
            continue
        if field.get('sourceKind') == 'eq-instruction':
            if (field.get('mappingStatus') == 'mapped' and field.get('currentViewAdmission') == 'accepted'
                    and not field.get('diagnostics') and field.get('depth') == 0
                    and field.get('separatorCp') is None and equation.get('status') in ('ready', 'partial')):
                candidates.append(field)
            continue
        if field.get("mappingStatus") == "mapped" and field.get("currentViewAdmission") == "accepted" and not field.get("diagnostics") and equation.get("sourceCoverage") == "accounted" and not equation.get("diagnostics") and isinstance(equation.get("text"), str) and equation["text"].strip():
            candidates.append(field)
    candidates.sort(key=lambda field: (field["beginCp"], field["endCp"]))
    accounting["candidateCount"] = len(candidates)
    if len(candidates) > max_candidates:
        omitted = len(candidates) - max_candidates
        candidates = candidates[:max_candidates]
        accounting["omittedCandidateCount"] = omitted
        notice = dict(code="DOC_BOOKMARK_CANDIDATES_TRUNCATED",
            message=f"Field entries produced more annotatable candidates than the configured candidate budget; only the first candidates in source CP order are annotated.",
            details=dict(budgetKey="maxWordBookmarkFieldCandidates", limit=max_candidates, omittedCandidateCount=omitted))
        diagnostics.append(notice)
        accounting["knownLosses"].append(dict(notice, knownLoss=True, severity="warning"))
    if not candidates:
        return [], diagnostics, accounting
    verified = read_equation_fields(cfb, document, table, parsed, config, decode_equations=False)
    apply_field_visibility(document, table, parsed, verified["entries"], config)
    by_cp = {entry["beginCp"]: entry for entry in verified["entries"]}
    result, source_ids, cps, cache = [], set(), set(), {}
    total = 0
    if any(any(type(field.get(k)) is not int for k in (("beginCp", "endCp") if field.get('sourceKind') == 'eq-instruction' else ("beginCp", "separatorCp", "endCp"))) for field in candidates):
        _reject("DOC_BOOKMARK_FIELD_INVALID", "Candidate field CPs are incomplete or malformed.")
    starts = [piece["cpStart"] for piece in parsed["pieces"]]
    for field in candidates:
        accounting["consideredCandidateCount"] += 1
        if field.get("originalSha256", original_hash) != original_hash:
            _reject("DOC_BOOKMARK_SOURCE_HASH_MISMATCH", "Field evidence belongs to a different original DOC.")
        source_id = field.get("sourceId")
        begin, separator, end = (field.get(k) for k in ("beginCp", "separatorCp", "endCp"))
        if field.get('sourceKind') == 'eq-instruction':
            from .word_binary_eq import instruction_sha256, HASH_ALGORITHM
            if not isinstance(source_id, str) or not source_id or len(source_id) > 256 or source_id in source_ids or begin in cps:
                _reject('DOC_BOOKMARK_FIELD_INVALID', 'EQ field identity is incomplete or duplicated.')
            source_ids.add(source_id)
            cps.add(begin)
            current = by_cp.get(begin) or {}
            digest = field.get('instructionSha256')
            if (current.get('sourceKind') != 'eq-instruction' or current.get('depth') != 0
                    or current.get('separatorCp') is not None or separator is not None
                    or current.get('endCp') != end or not isinstance(digest, str) or not _HASH.fullmatch(digest)
                    or field.get('instructionHashAlgorithm') != HASH_ALGORITHM
                    or current.get('instructionSha256') != digest
                    or instruction_sha256(field.get('instruction'), field.get('instructionRuns')) != digest):
                _reject('DOC_BOOKMARK_EQ_MISMATCH', 'EQ instruction identity does not match independently verified source bytes.', beginCp=begin)
            if current.get('currentViewAdmission') not in ('accepted', 'not-established'):
                _reject('DOC_BOOKMARK_EQ_MISMATCH', 'EQ instruction display admission does not match independently verified source bytes.', beginCp=begin)
            if (current.get('currentViewAdmission') != 'accepted' or current.get('mappingStatus') != 'mapped'
                    or current.get('diagnostics')
                    or any(field.get('equation', {}).get(key) != current.get('equation', {}).get(key)
                           for key in ('status', 'sourceCoverage', 'text', 'diagnostics'))):
                degrade(field, 'DOC_BOOKMARK_EQ_REPRESENTATION_DEGRADED',
                        'Candidate keeps its source structure but its fresh EQ representation could not be re-established; this field is not annotated.',
                        admission_details(current))
                continue
            identity = dict(originalSha256=original_hash, beginCp=begin, endCpExclusive=end + 1,
                            fieldSourceId=source_id, sourceKind='eq-instruction', instructionSha256=digest)
            name = 'dshEq_' + sha256(json.dumps(identity, sort_keys=True, separators=(',', ':')).encode()).hexdigest()[:24]
            result.append(dict(name=name, **{k: v for k, v in identity.items() if k != 'originalSha256'}))
            continue
        if not isinstance(source_id, str) or not source_id or len(source_id) > 256 or source_id in source_ids or any(type(cp) is not int for cp in (begin, separator, end)) or begin in cps:
            _reject("DOC_BOOKMARK_FIELD_INVALID", "Candidate field identity is incomplete or duplicated.")
        source_ids.add(source_id)
        cps.add(begin)
        current = by_cp.get(begin) or {}
        if not current or current.get("mappingStatus") != "mapped" or any(current.get(k) != field.get(k) for k in ("separatorCp", "endCp", "storagePath")):
            _reject("DOC_BOOKMARK_FIELD_MISMATCH", "Candidate field does not match freshly verified source structure.", beginCp=begin)
        if current.get("currentViewAdmission") not in ("accepted", "not-established"):
            _reject("DOC_BOOKMARK_FIELD_MISMATCH", "Fresh source admission excludes this candidate field.", beginCp=begin)
        if current.get("currentViewAdmission") != "accepted":
            degrade(field, "DOC_BOOKMARK_ADMISSION_DEGRADED",
                    "Candidate keeps its source structure but its fresh current-view admission could not be re-established; this field is not annotated.",
                    admission_details(current))
            continue
        if end != separator + 2 or _code_at(document, parsed["pieces"], starts, separator + 1) != 1:
            continue
        if field.get('sourceKind') == 'cached-picture':
            from .word_field_pictures import picture_payload
            picture, verified_picture = field.get('picture') or {}, current.get('picture') or {}
            if (current.get('sourceKind') != 'cached-picture' or current.get('fieldType') != 35
                    or field.get('fieldType') != 35 or current.get('depth') != 0 or current.get('diagnostics')
                    or any(picture.get(key) != verified_picture.get(key)
                           for key in ('status', 'mediaType', 'sha256', 'payloadBase64', 'width', 'height', 'byteLength'))
                    or any(picture.get('provenance', {}).get(key) != verified_picture.get('provenance', {}).get(key)
                           for key in ('stream', 'picLocation', 'ranges', 'picf', 'shape', 'fbse', 'blip', 'png', 'identity', 'displayRole'))):
                _reject('DOC_BOOKMARK_PICTURE_MISMATCH', 'Cached picture identity does not match independently verified source bytes.', beginCp=begin)
            picture_payload(picture, config)
            identity = dict(originalSha256=original_hash, beginCp=begin, endCpExclusive=end + 1,
                fieldSourceId=source_id, sourceKind='cached-picture', pictureSha256=picture['sha256'],
                picLocation=picture['provenance']['picLocation'])
            name = 'dshPic_' + sha256(json.dumps(identity, sort_keys=True, separators=(',', ':')).encode()).hexdigest()[:24]
            result.append(dict(name=name, **{k: v for k, v in identity.items() if k != 'originalSha256'}))
            continue
        storage = field["storagePath"]
        stream = storage + "/Equation Native"
        equation = field["equation"]
        provenance = equation.get("provenance")
        declared_hash = equation.get("streamSha256") or (provenance.get("streamSha256") if isinstance(provenance, dict) else None)
        if not isinstance(declared_hash, str) or not _HASH.fullmatch(declared_hash):
            _reject("DOC_BOOKMARK_EQUATION_HASH_MISSING", "Field equation lacks a complete native-stream hash.", beginCp=begin)
        if stream not in cache:
            size = cfb.get_size(stream)
            max_stream = min(config.get("maxWordBookmarkEquationBytes", 1_000_028), 1_000_028)
            if size > max_stream:
                accounting["rejectedEquationStreamCandidateCount"] += 1
                if len(diagnostics) < MAX_CANDIDATE_DIAGNOSTICS:
                    diagnostics.append(dict(code="DOC_BOOKMARK_EQUATION_STREAM_REJECTED",
                        message="Candidate native equation stream exceeds its single-object byte profile; this field is not annotated.",
                        details=dict(fieldSourceId=field.get("sourceId"), beginCp=field.get("beginCp"), stream=stream,
                                     streamBytes=size, budgetKey="maxWordBookmarkEquationBytes", limit=max_stream)))
                continue
            max_total = config.get("maxWordBookmarkEquationTotalBytes", DEFAULT_MAX_BOOKMARK_EQUATION_TOTAL_BYTES)
            if total + size > max_total:
                degrade(field, "DOC_BOOKMARK_EQUATION_TOTAL_DEGRADED",
                        "Candidate keeps its source structure but the cumulative native-equation byte budget is exhausted; this field is not annotated.",
                        dict(stream=stream, streamBytes=size, budgetKey="maxWordBookmarkEquationTotalBytes",
                             limit=max_total, consumedBytes=total))
                accounting["degradedEquationTotalBytes"] += size
                continue
            total += size
            payload = cfb.openstream(stream).read()
            decoded = decode_equation_native_stream(payload)
            cache[stream] = sha256(payload).hexdigest(), decoded
        stream_hash, decoded = cache[stream]
        if stream_hash != declared_hash or decoded.get("sourceCoverage") != "accounted" or decoded.get("diagnostics") or not decoded.get("text", "").strip():
            _reject("DOC_BOOKMARK_EQUATION_MISMATCH", "Candidate equation hash or complete interpretation is not independently verified.", beginCp=begin)
        identity = dict(originalSha256=original_hash, beginCp=begin, endCpExclusive=end + 1,
                        fieldSourceId=source_id, streamSha256=stream_hash, storagePath=storage)
        name = "dshEq_" + sha256(json.dumps(identity, sort_keys=True, separators=(",", ":")).encode()).hexdigest()[:24]
        result.append(dict(name=name, **{k: v for k, v in identity.items() if k != "originalSha256"}))
    if any(a["endCpExclusive"] > b["beginCp"] for a, b in zip(result, result[1:])):
        _reject("DOC_BOOKMARK_FIELD_INVALID", "Eligible field ranges overlap.")
    if degraded or accounting["rejectedEquationStreamCandidateCount"]:
        accounting["knownLosses"].append(dict(code="DOC_BOOKMARK_CANDIDATES_DEGRADED", knownLoss=True, severity="warning",
            message=f"{degraded + accounting['rejectedEquationStreamCandidateCount']} of {accounting['candidateCount']} candidate field(s) keep their source structure but were not annotated; candidates accepted before the limit keep their markers.",
            details=dict(degradedCandidateCount=degraded, rejectedEquationStreamCandidateCount=accounting["rejectedEquationStreamCandidateCount"],
                         candidateCount=accounting["candidateCount"], annotatedCount=len(result), reasons=dict(sorted(degraded_reasons.items())))))
    return result, diagnostics, accounting


def prepare_field_bookmarks(source, output, fields, config=None, *, expected_sha256=None):
    config = config or {}
    source, output = Path(source), Path(output)
    result = dict(schema="doc-field-bookmarks-v1", status="unavailable", changed=False,
                  originalSha256=None, preparedSha256=None, preparedPath=None, normalizationPath=str(source),
                  mapping=[], diagnostics=[], knownLosses=[], candidateAccounting=None, specifications=SPECIFICATIONS,
                  boundaries=["Only CFB v3 regular WordDocument/Table streams are prepared.",
                              "Table extension allocates new sectors, growing FAT and DIFAT sectors with the header FAT/DIFAT fields while every original stream byte outside the Table append and the bookmark FIB pairs stays unchanged.",
                              "Unicode bookmark names, ordinary range flags and all document-part sentinels are verified; column bookmarks are unsupported.",
                              "The candidate budget keeps the first candidates in source CP order and records the omitted count as a known loss; a candidate whose fresh admission or representation is not re-established is skipped with its own diagnostic.",
                              "OLE markers require one cached U+0001 and complete native equation interpretation; EQ display markers require independently reverified instruction/style identity and visibility, without a cached result.",
                              "Picture markers require one cached U+0001, independently reverified PICF PNG identity, primary-display pib role and accepted source visibility.",
                              "Markers establish no normalized identity until unique matching boundaries and their enclosed content are independently verified."])
    created = False
    try:
        if not isinstance(fields, list) or any(not isinstance(field, dict) for field in fields):
            _reject("DOC_BOOKMARK_FIELD_INVALID", "Field evidence must be a bounded array of objects.")
        if source.resolve() == output.resolve() or output.exists() or output.is_symlink():
            _reject("DOC_BOOKMARK_OUTPUT_INVALID", "Prepared output must be a new path distinct from the original.")
        max_input = config.get("maxInputBytes", 100 * 1024**2)
        size = source.stat().st_size
        if not source.is_file():
            _reject("DOC_BOOKMARK_SOURCE_INVALID", "Preparation requires a regular original DOC file.")
        if size > max_input:
            _reject("DOC_BOOKMARK_BUDGET_EXCEEDED", "Original DOC exceeds its preparation input-byte budget.")
        original = _read_bounded(source, max_input)
        if len(original) != size:
            _reject("DOC_BOOKMARK_SOURCE_CHANGED", "Original DOC size changed during preparation.")
        original_hash = sha256(original).hexdigest()
        result["originalSha256"] = original_hash
        hash_values = [f.get("originalSha256") for f in fields if f.get("originalSha256") is not None]
        if any(not isinstance(value, str) or not _HASH.fullmatch(value) for value in hash_values):
            _reject("DOC_BOOKMARK_SOURCE_HASH_MISMATCH", "Original field hash evidence is malformed.")
        hashes = set(hash_values)
        expected = expected_sha256 or (next(iter(hashes)) if len(hashes) == 1 else None)
        if not isinstance(expected, str) or not _HASH.fullmatch(expected) or expected != original_hash or any(value != original_hash for value in hashes):
            _reject("DOC_BOOKMARK_SOURCE_HASH_MISMATCH", "Preparation requires matching original source-hash evidence.")
        cfb = _Cfb(original, config)
        word_path = cfb.path("WordDocument")
        document = cfb.openstream("WordDocument").read()
        flags = _u16(document, 10)
        if flags & (0x0100 | 0x8000) or cfb.exists("EncryptedPackage"):
            _reject("DOC_BOOKMARK_ENCRYPTED", "Encrypted or obfuscated DOC cannot receive plaintext identity metadata.")
        table_path = cfb.path("1Table" if flags & 0x0200 else "0Table")
        table = cfb.openstream("1Table" if flags & 0x0200 else "0Table").read()
        parsed = read_pieces(document, table, config)
        mapping, candidate_diagnostics, candidate_accounting = _eligible(cfb, document, table, parsed, fields, original_hash, config)
        result["diagnostics"].extend(candidate_diagnostics)
        result["candidateAccounting"] = candidate_accounting
        if candidate_accounting["knownLosses"]:
            result["knownLosses"] = candidate_accounting["knownLosses"]
        if not mapping:
            result["status"] = "not-needed"
            return result
        old, sentinel, pair_base = _bookmarks(document, table, parsed, config)
        fib_start, fib_end = pair_base + 21 * 8, pair_base + 24 * 8
        for piece in parsed["pieces"]:
            if piece["offset"] < fib_end and piece["offset"] + piece["byteLength"] > fib_start:
                _reject("DOC_BOOKMARK_TEXT_OVERLAP", "A live text piece overlaps the FIB bookmark pairs; annotation would change source text.",
                        pieceIndex=piece["index"], offset=piece["offset"], byteLength=piece["byteLength"])
        endpoints = {cp for record in old for cp in (record["beginCp"], record["endCpExclusive"])}
        eligible = []
        for marker in mapping:
            if marker["beginCp"] in endpoints or marker["endCpExclusive"] in endpoints:
                result["diagnostics"].append(dict(code="DOC_BOOKMARK_ENDPOINT_TIE", message="Existing bookmark endpoint shares the candidate boundary; this field is not annotated.",
                    details=dict(fieldSourceId=marker["fieldSourceId"], beginCp=marker["beginCp"], endCpExclusive=marker["endCpExclusive"])))
            else:
                eligible.append(marker)
        mapping = eligible
        if not mapping:
            result["status"] = "not-needed"
            return result
        if len(old) + len(mapping) > min(0x3FFB, config.get("maxWordBookmarks", 16000)):
            _reject("DOC_BOOKMARK_BUDGET_EXCEEDED", "Combined bookmark count exceeds its supported budget.")
        names = {entry["name"].casefold() for entry in old}
        for marker in mapping:
            if marker["name"].casefold() in names:
                _reject("DOC_BOOKMARK_NAME_COLLISION", "A source identity marker collides with an existing bookmark name.")
            names.add(marker["name"].casefold())
        added = [dict(**marker, flags=0x4000) for marker in mapping]
        tables = _encode_bookmarks(old, added, sentinel)
        appendix, changes, cursor = b"".join(tables), [], len(table)
        if len(appendix) > config.get("maxWordBookmarkAppendBytes", 4 * 1024**2):
            _reject("DOC_BOOKMARK_BUDGET_EXCEEDED", "Bookmark append metadata exceeds its byte budget.")
        expected_word = bytearray(document)
        for index, payload in zip((21, 22, 23), tables):
            value = struct.pack("<II", cursor, len(payload))
            changes.append((pair_base + index * 8, value))
            expected_word[pair_base + index * 8:pair_base + (index + 1) * 8] = value
            cursor += len(payload)
        prepared, additional, appended_tables = cfb.extend_table(table_path, appendix, word_path, changes, config)
        check = _Cfb(prepared, config)
        if set(check.streams) != set(cfb.streams) or any(check.streams[p] != (bytes(expected_word) if p == word_path else table + appendix if p == table_path else value) for p, value in cfb.streams.items()):
            _reject("DOC_BOOKMARK_INTEGRITY_FAILED", "Prepared streams changed outside the allowed FIB bookmark pairs and Table append.")
        preserved, new_sentinel, _ = _bookmarks(check.streams[word_path], check.streams[table_path], parsed, config)
        expected_records = {(r["name"], r["beginCp"], r["endCpExclusive"], r["flags"]) for r in [*old, *added]}
        if new_sentinel != sentinel or {(r["name"], r["beginCp"], r["endCpExclusive"], r["flags"]) for r in preserved} != expected_records:
            _reject("DOC_BOOKMARK_INTEGRITY_FAILED", "Prepared bookmark records did not round-trip exactly.")
        if sha256(_read_bounded(source, max_input)).hexdigest() != original_hash:
            _reject("DOC_BOOKMARK_SOURCE_CHANGED", "Original DOC changed before the prepared copy could be committed.")
        with output.open("xb") as handle:
            created = True
            if handle.write(prepared) != len(prepared):
                raise OSError("Prepared DOC write was incomplete")
        result.update(status="prepared", changed=True, preparedSha256=sha256(prepared).hexdigest(), preparedPath=str(output),
                      normalizationPath=str(output), mapping=mapping,
                      allocation=dict(originalBytes=len(original), preparedBytes=len(prepared), appendedTableBytes=len(appendix),
                                      appendedSectors=additional, appendedFatSectors=appended_tables[0], appendedDifatSectors=appended_tables[1],
                                      originalBookmarkCount=len(old), preparedBookmarkCount=len(preserved)),
                      integrity=dict(allOtherStreamsUnchanged=True, originalTablePrefixUnchanged=True,
                                     wordDocumentChanges="bookmark FIB pairs 21/22/23 only", originalSourceUnchanged=True))
        created = False
    except (BookmarkPreparationUnavailable, BinaryTextError, MtefError, DocumentError, OSError, ValueError, struct.error) as error:
        if handling_memory_exhaustion():
            raise
        result["diagnostics"].append(dict(code=getattr(error, "code", "DOC_BOOKMARK_PREPARATION_UNAVAILABLE"),
            message=str(error)[:500], details=getattr(error, "details", {})))
    finally:
        if created:
            output.unlink(missing_ok=True)
    return result
