import hashlib
from pathlib import Path
import struct
from .errors import DocumentError


FREE, END, FATSECT, DIFSECT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFC
SIGNATURE = bytes.fromhex("d0cf11e0a1b11ae1")


def invalid(message):
    raise DocumentError("DOCUMENT_CORRUPT", message, "inspect", reason="legacy-container-padding-unproven", backend="legacy-container")


def prove_tail_padding(data):
    if len(data) < 512 or data[:8] != SIGNATURE:
        invalid("Legacy container header is unavailable or invalid.")
    major, byte_order, shift, mini_shift = struct.unpack_from("<HHHH", data, 26)
    if (major, byte_order, shift, mini_shift) != (3, 0xFFFE, 9, 6):
        invalid("Tail padding preparation supports only CFB version 3.")
    if any(data[8:24]) or any(data[34:40]) or struct.unpack_from("<I", data, 40)[0] != 0:
        invalid("CFB header reserved fields are invalid.")
    cutoff = struct.unpack_from("<I", data, 56)[0]
    if cutoff != 4096:
        invalid("CFB mini-stream cutoff is unsupported.")
    remainder = (len(data) - 512) % 512
    if not remainder:
        return 0
    sector_count = (len(data) - 512 + 511) // 512
    last = sector_count - 1
    owners, mini_owners = {}, {}

    def sector(sid, *, full=True):
        if sid >= sector_count:
            invalid("CFB sector reference is outside the existing file.")
        result = data[512 + sid * 512:512 + (sid + 1) * 512]
        if full and len(result) != 512:
            invalid("CFB allocation metadata occupies an incomplete sector.")
        return result

    def own(sid, owner):
        if sid in owners:
            invalid("CFB allocation chains overlap or contain a cycle.")
        sector(sid, full=False)
        owners[sid] = owner

    fat_count, directory_start = struct.unpack_from("<II", data, 44)
    mini_start, mini_count, difat_start, difat_count = struct.unpack_from("<IIII", data, 60)
    if not fat_count or fat_count > sector_count or difat_count > sector_count or mini_count > sector_count:
        invalid("CFB allocation table counts are invalid.")
    if fat_count != (sector_count + 127) // 128 or difat_count != max(0, (fat_count - 109 + 126) // 127):
        invalid("CFB allocation tables exceed the minimal proof coverage.")
    fat_ids = list(struct.unpack_from("<109I", data, 76))
    difat_ids, cursor = [], difat_start
    for _ in range(difat_count):
        own(cursor, "DIFAT")
        difat_ids.append(cursor)
        values = struct.unpack("<128I", sector(cursor))
        fat_ids.extend(values[:-1])
        cursor = values[-1]
    if cursor != END:
        invalid("CFB DIFAT chain does not end at its declared length.")
    listed = [sid for sid in fat_ids if sid != FREE]
    if len(listed) != fat_count or len(set(listed)) != len(listed) or any(sid == FREE for sid in fat_ids[:fat_count]) or any(sid != FREE for sid in fat_ids[fat_count:]):
        invalid("CFB DIFAT lists duplicate or undeclared FAT sectors.")
    fat = []
    for sid in listed:
        own(sid, "FAT")
        fat.extend(struct.unpack("<128I", sector(sid)))
    if len(fat) < sector_count or any(value != FREE for value in fat[sector_count:]):
        invalid("CFB FAT contains allocations beyond the existing file.")
    if any(fat[sid] != FATSECT for sid in listed) or any(fat[sid] != DIFSECT for sid in difat_ids):
        invalid("CFB FAT metadata sector markers are invalid.")

    def chain(start, owner, count=None, *, metadata=False):
        result, cursor = [], start
        while cursor != END:
            if len(result) >= sector_count or count is not None and len(result) >= count:
                invalid("CFB stream chain exceeds its declared length.")
            own(cursor, owner)
            sector(cursor, full=metadata)
            result.append(cursor)
            cursor = fat[cursor]
        if count is not None and len(result) != count:
            invalid("CFB stream chain is shorter than its declared length.")
        return result

    directory_ids = chain(directory_start, "directory", metadata=True)
    if not directory_ids:
        invalid("CFB directory chain is empty.")
    if len(directory_ids) * 4 > 10000:
        invalid("CFB directory exceeds its proof budget.")
    directory = b"".join(sector(sid) for sid in directory_ids)
    entries = []
    for offset in range(0, len(directory), 128):
        raw = directory[offset:offset + 128]
        name_length, kind, color = struct.unpack_from("<HBB", raw, 64)
        left, right, child = struct.unpack_from("<III", raw, 68)
        start, size = struct.unpack_from("<IQ", raw, 116)
        if kind != 0:
            if kind not in (1, 2, 5) or color not in (0, 1) or not 2 <= name_length <= 64 or name_length % 2 or raw[name_length - 2:name_length] != b"\0\0":
                invalid("CFB directory entry metadata is invalid.")
            if size > 0x80000000:
                invalid("CFB version 3 stream size is invalid.")
            if kind == 1 and (start or size) or kind == 2 and child != FREE:
                invalid("CFB storage or stream directory fields are invalid.")
        entries.append(dict(kind=kind, left=left, right=right, child=child, start=start, size=size))
    root = entries[0]
    if root["kind"] != 5 or root["left"] != FREE or root["right"] != FREE:
        invalid("CFB root directory entry is invalid.")
    reachable, pending = {0}, [root["child"]]
    while pending:
        ident = pending.pop()
        if ident == FREE:
            continue
        if ident >= len(entries) or ident in reachable or entries[ident]["kind"] not in (1, 2):
            invalid("CFB directory tree has an invalid reference, overlap or cycle.")
        reachable.add(ident)
        entry = entries[ident]
        pending.extend((entry["left"], entry["right"]))
        if entry["kind"] == 1:
            pending.append(entry["child"])
    if any(entry["kind"] and index not in reachable for index, entry in enumerate(entries)):
        invalid("CFB directory contains unreachable allocated entries.")
    root_size = root["size"]
    if root_size > len(data) or root_size % 64:
        invalid("CFB root mini-stream does not contain complete mini sectors.")
    if mini_count != (root_size + 8191) // 8192:
        invalid("CFB MiniFAT exceeds the minimal proof coverage.")
    mini_ids = chain(mini_start, "MiniFAT", mini_count, metadata=True)
    mini_fat = [value for sid in mini_ids for value in struct.unpack("<128I", sector(sid))]
    root_ids = chain(root["start"], "mini-stream", (root_size + 511) // 512)
    partial_used = None

    def check_stream_bytes(ids, size):
        nonlocal partial_used
        if ids and last in ids:
            if ids[-1] != last:
                invalid("CFB partial sector occurs before a stream's final sector.")
            used = size - (len(ids) - 1) * 512
            if used > remainder:
                invalid("CFB incomplete sector is missing live stream bytes.")
            partial_used = used

    check_stream_bytes(root_ids, root_size)
    mini_capacity = root_size // 64
    if mini_capacity > len(mini_fat) or any(value != FREE for value in mini_fat[mini_capacity:]):
        invalid("CFB MiniFAT contains allocations beyond the mini-stream.")
    for ident in sorted(reachable - {0}):
        entry = entries[ident]
        if entry["kind"] != 2:
            continue
        size, start = entry["size"], entry["start"]
        if not size:
            if start != END:
                invalid("CFB empty stream contains an allocation reference.")
            continue
        if size >= cutoff:
            ids = chain(start, f"stream:{ident}", (size + 511) // 512)
            check_stream_bytes(ids, size)
        else:
            cursor = start
            for _ in range((size + 63) // 64):
                if cursor >= mini_capacity or cursor in mini_owners:
                    invalid("CFB mini-stream chains overlap, cycle or reference missing data.")
                mini_owners[cursor] = ident
                cursor = mini_fat[cursor]
            if cursor != END:
                invalid("CFB mini-stream chain does not end at its declared length.")
    if any(value != FREE and sid not in owners for sid, value in enumerate(fat[:sector_count])):
        invalid("CFB FAT contains unreachable allocated sectors.")
    if any(value != FREE and sid not in mini_owners for sid, value in enumerate(mini_fat[:mini_capacity])):
        invalid("CFB MiniFAT contains unreachable allocated mini sectors.")
    if partial_used is None:
        invalid("CFB incomplete sector is not proven trailing stream padding.")
    return 512 - remainder


def prepare_legacy_container(source, output_dir, fmt, config):
    if fmt not in ("doc", "xls", "ppt"):
        raise DocumentError("DOCUMENT_UNSUPPORTED_FORMAT", "Container preparation requires a legacy Office format.")
    maximum = config.get("maxInputBytes", 100 * 1024**2)
    if source.stat().st_size > maximum:
        raise DocumentError("DOCUMENT_TOO_LARGE", "Document exceeds the input byte limit.")
    with source.open("rb") as stream:
        data = stream.read(maximum + 1)
    if len(data) > maximum:
        raise DocumentError("DOCUMENT_TOO_LARGE", "Document exceeds the input byte limit.")
    if len(data) < 512 or data[:8] != SIGNATURE:
        invalid("Legacy container header is unavailable or invalid.")
    shift = struct.unpack_from("<H", data, 30)[0]
    if shift not in (9, 12):
        invalid("CFB sector size is invalid.")
    source_hash = hashlib.sha256(data).hexdigest()
    if len(data) % (1 << shift) == 0:
        return dict(modified=False, paddingBytes=0, sourceSha256=source_hash, preparedSha256=source_hash, artifacts={}, format=fmt)
    padding = prove_tail_padding(data)
    if len(data) + padding > maximum:
        raise DocumentError("DOCUMENT_TOO_LARGE", "Prepared document exceeds the input byte limit.")
    prepared = data + bytes(padding)
    output_dir = Path(output_dir)
    target = output_dir / ("prepared." + fmt)
    if target.resolve() == source.resolve():
        raise DocumentError("DOCUMENT_INVALID_ARGUMENT", "Prepared artifact must be separate from its source.")
    output_dir.mkdir(parents=True, exist_ok=True)
    with target.open("xb") as output:
        output.write(prepared)
    return dict(modified=True, paddingBytes=padding, sourceSha256=source_hash,
                preparedSha256=hashlib.sha256(prepared).hexdigest(), artifacts={"source": target.name}, format=fmt)
