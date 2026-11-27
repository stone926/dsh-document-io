import hashlib
import shutil
import struct
from .errors import DocumentError

MAPPING_VERSION = "ppt-live-persist-1"


def unavailable():
    raise DocumentError("DOCUMENT_PAGE_MAPPING_UNAVAILABLE", "Live PPT slide order or hidden-slide metadata could not be verified.",
                        "inspect", reason="page-mapping-unavailable", backend="legacy-container")


def slide_metadata(data, current_user, max_slides=200, *, include_order=True, hidden_flag_offsets=None):
    read_count = 0
    def record(buffer, offset, expected=None):
        nonlocal read_count
        read_count += 1
        if read_count > 1_000_000 or offset < 0 or offset + 8 > len(buffer):
            unavailable()
        flags, kind, size = struct.unpack_from("<HHI", buffer, offset)
        start, end = offset + 8, offset + 8 + size
        if end > len(buffer) or expected is not None and kind != expected:
            unavailable()
        return flags, kind, start, end

    def children(start, end):
        while start < end:
            flags, kind, body, finish = record(data, start)
            if finish > end:
                unavailable()
            yield flags, kind, body, finish
            start = finish

    flags, _, start, end = record(current_user, 0, 0x0FF6)
    if flags != 0 or end - start < 20:
        unavailable()
    size, token, edit = struct.unpack_from("<III", current_user, start)
    if size != 20 or token != 0xE391C05F:
        unavailable()
    directory, visited, doc_ref = {}, set(), None
    while True:
        if edit in visited or len(visited) >= 4096:
            unavailable()
        visited.add(edit)
        flags, _, body, finish = record(data, edit, 0x0FF5)
        if flags != 0 or finish - body not in (28, 32):
            unavailable()
        previous, persist, reference = struct.unpack_from("<III", data, body + 8)
        if doc_ref is None:
            doc_ref = reference
        if reference != 1 or not previous < persist < edit:
            unavailable()
        if finish - body == 32 and struct.unpack_from("<I", data, body + 28)[0] != 0:
            unavailable()
        flags, _, offset, stop = record(data, persist, 0x1772)
        if flags != 0:
            unavailable()
        per_edit = set()
        while offset < stop:
            if offset + 4 > stop:
                unavailable()
            packed = struct.unpack_from("<I", data, offset)[0]
            offset += 4
            ident, count = packed & 0xFFFFF, packed >> 20
            if not 1 <= ident <= 0xFFFFE or not count or ident + count - 1 > 0xFFFFE or offset + count * 4 > stop:
                unavailable()
            for n in range(count):
                target = struct.unpack_from("<I", data, offset)[0]
                offset += 4
                if ident + n in per_edit or not previous <= target < persist:
                    unavailable()
                per_edit.add(ident + n)
                directory.setdefault(ident + n, target)
                if len(directory) > 100_000:
                    unavailable()
        if previous == 0:
            break
        edit = previous
    if doc_ref not in directory:
        unavailable()
    flags, _, body, end = record(data, directory[doc_ref], 0x03E8)
    if flags != 0xF:
        unavailable()
    slide_lists = [(b, e) for f, kind, b, e in children(body, end) if kind == 0x0FF0 and f == 0xF]
    if len(slide_lists) != 1:
        unavailable()
    ids, slides, hidden, persisted, live_slides, verified = set(), [], [], set(), 0, 0
    for flags, kind, body, end in children(*slide_lists[0]):
        if kind != 0x03F3:
            continue
        if flags != 0 or end - body != 20:
            unavailable()
        persist_ref = struct.unpack_from("<I", data, body)[0]
        slide_id = struct.unpack_from("<I", data, body + 12)[0]
        if persist_ref not in directory or slide_id in ids or persist_ref in persisted:
            unavailable()
        ids.add(slide_id)
        persisted.add(persist_ref)
        live_slides += 1
        if verified >= max_slides:
            continue
        flags, _, body, end = record(data, directory[persist_ref], 0x03EE)
        if flags != 0xF:
            unavailable()
        infos = [(f, b, e) for f, kind, b, e in children(body, end) if kind == 0x03F9]
        if len(infos) > 1:
            unavailable()
        is_hidden = False
        if infos:
            flags, body, end = infos[0]
            if flags != 0 or end - body != 16:
                unavailable()
            is_hidden = bool(struct.unpack_from("<H", data, body + 10)[0] & 0x4)
        verified += 1
        if include_order:
            slides.append(dict(order=verified, slideId=slide_id, persistId=persist_ref, hidden=is_hidden))
        if is_hidden:
            hidden.append(verified)
            if hidden_flag_offsets is not None:
                hidden_flag_offsets.append(body + 10)
    if not verified:
        unavailable()
    truncated = live_slides - verified
    result = dict(slideCount=verified, pageCount=verified, hiddenSlides=hidden,
                  liveSlideCount=live_slides, truncatedSlideCount=truncated, mappingVersion=MAPPING_VERSION,
                  pageMapping="truncated" if truncated else "source-order-verified")
    if include_order:
        result["sourceSlideOrder"] = slides
    if truncated:
        result["knownLosses"] = [dict(code="DOCUMENT_PAGE_MAPPING_TRUNCATED", knownLoss=True, severity="warning",
            message=f"Live persist directory lists {live_slides} slides; the first {verified} are recorded in source order and {truncated} are omitted.",
            details=dict(recordedSlideCount=verified, omittedSlideCount=truncated, liveSlideCount=live_slides, slideBudget=max_slides))]
    return result


def prepare_slide_pdf(source, output, config):
    import olefile
    from .validation import inspect_source
    inspection = inspect_source(source, "ppt", config, page_limit=False)
    if inspection.get("pageMapping") != "source-order-verified":
        unavailable()
    with source.open("rb") as stream:
        inspection["sourceSha256"] = hashlib.file_digest(stream, "sha256").hexdigest()
    if not inspection["hiddenSlides"]:
        return inspection
    output.mkdir(mode=0o700)
    target = output / "visible.ppt"
    with source.open("rb") as original, target.open("xb") as copy:
        shutil.copyfileobj(original, copy)
    with olefile.OleFileIO(target, write_mode=True, raise_defects=olefile.DEFECT_FATAL) as ole:
        current_user = ole.openstream("Current User").read()
        data = bytearray(ole.openstream("PowerPoint Document").read())
        offsets = []
        before = slide_metadata(data, current_user, max_slides=100_000, hidden_flag_offsets=offsets)
        if before["hiddenSlides"] != inspection["hiddenSlides"] or len(offsets) != len(set(offsets)):
            unavailable()
        for position in offsets:
            data[position] &= ~4
        ole.write_stream("PowerPoint Document", bytes(data))
    with olefile.OleFileIO(target, raise_defects=olefile.DEFECT_FATAL) as ole:
        after = slide_metadata(ole.openstream("PowerPoint Document").read(), ole.openstream("Current User").read(), max_slides=100_000)
    def order(metadata):
        return [(slide["slideId"], slide["persistId"]) for slide in metadata["sourceSlideOrder"]]
    if after["hiddenSlides"] or order(before) != order(after):
        unavailable()
    with target.open("rb") as stream:
        inspection["preparedSha256"] = hashlib.file_digest(stream, "sha256").hexdigest()
    return {**inspection, "artifacts": {"source": target.name}}
