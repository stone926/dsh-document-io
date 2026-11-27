import struct
import pytest
from dsh_document_worker.errors import DocumentError
from dsh_document_worker.legacy_ppt import slide_metadata


def record(kind, payload=b"", flags=0):
    return struct.pack("<HHI", flags, kind, len(payload)) + payload


def slide(hidden=False):
    info = bytearray(16)
    struct.pack_into("<H", info, 10, 4 if hidden else 0)
    return record(0x03EE, record(0x03F9, info), 0xF)


def document(entries):
    refs = b"".join(record(0x03F3, struct.pack("<IIIII", persist, 0, 0, ident, 0)) for persist, ident in entries)
    master = record(0x0FF0, record(0x03F3, bytes(20)), 0x1F)
    notes = record(0x0FF0, record(0x03F3, bytes(20)), 0x2F)
    return record(0x03E8, master + record(0x0FF0, refs, 0xF) + notes, 0xF)


def persist(entries):
    return record(0x1772, b"".join(struct.pack("<II", 0x100000 | ident, offset) for ident, offset in entries))


def edit(previous, directory):
    payload = bytearray(28)
    struct.pack_into("<III", payload, 8, previous, directory, 1)
    return record(0x0FF5, payload)


def fixture():
    data = bytearray()
    def add(value):
        offset = len(data)
        data.extend(value)
        return offset
    a, b, c = add(slide()), add(slide()), add(slide())
    initial_doc = add(document([(2, 101), (3, 102), (4, 103)]))
    initial_dir = add(persist([(1, initial_doc), (2, a), (3, b), (4, c)]))
    first_edit = add(edit(0, initial_dir))
    new_b = add(slide(True))
    new_doc = add(document([(4, 103), (3, 102)]))
    new_dir = add(persist([(1, new_doc), (3, new_b)]))
    last_edit = add(edit(first_edit, new_dir))
    current = record(0x0FF6, struct.pack("<IIIII", 20, 0xE391C05F, last_edit, 0x03F40000, 3))
    return data, current, last_edit


def test_live_ppt_metadata_excludes_deleted_and_uses_latest_hidden_state():
    data, current, _ = fixture()
    result = slide_metadata(data, current)
    assert result["slideCount"] == 2 and result["hiddenSlides"] == [2]
    assert [s["slideId"] for s in result["sourceSlideOrder"]] == [103, 102]
    assert [s["persistId"] for s in result["sourceSlideOrder"]] == [4, 3]
    assert result["sourceSlideOrder"][1]["hidden"]


def test_source_slide_view_clears_only_live_hidden_flags_and_preserves_slide_ids():
    data, current, _ = fixture()
    offsets = []
    before = slide_metadata(data, current, hidden_flag_offsets=offsets)
    assert before["hiddenSlides"] == [2] and len(offsets) == 1
    visible = bytearray(data)
    for position in offsets:
        visible[position] &= ~4
    after = slide_metadata(visible, current)
    assert after["hiddenSlides"] == []
    assert [slide["slideId"] for slide in after["sourceSlideOrder"]] == [103, 102]
    assert slide_metadata(data, current)["hiddenSlides"] == [2]


@pytest.mark.parametrize("case", ["cycle", "missing-user", "bad-directory", "truncated", "encrypted"])
def test_ppt_mapping_unknown_fails_closed(case):
    data, current, last_edit = fixture()
    if case == "cycle":
        struct.pack_into("<I", data, last_edit + 16, last_edit)
    elif case == "missing-user":
        current = b""
    elif case == "bad-directory":
        struct.pack_into("<I", data, last_edit + 20, len(data) + 100)
    elif case == "truncated":
        data = data[:-1]
    else:
        current = bytearray(current)
        struct.pack_into("<I", current, 12, 0xF3D1C4DF)
    with pytest.raises(DocumentError) as error:
        slide_metadata(data, current)
    assert error.value.code == "DOCUMENT_PAGE_MAPPING_UNAVAILABLE"


def test_ppt_source_count_budget_truncates_without_refusing_the_document():
    data, current, _ = fixture()
    result = slide_metadata(data, current, max_slides=1)
    assert result["slideCount"] == 1 and result["pageCount"] == 1
    assert result["liveSlideCount"] == 2 and result["truncatedSlideCount"] == 1
    assert result["pageMapping"] == "truncated"
    assert [s["slideId"] for s in result["sourceSlideOrder"]] == [103]
    assert result["sourceSlideOrder"][0]["order"] == 1
    loss = result["knownLosses"][0]
    assert loss["code"] == "DOCUMENT_PAGE_MAPPING_TRUNCATED" and loss["knownLoss"] is True
    assert loss["details"] == dict(recordedSlideCount=1, omittedSlideCount=1, liveSlideCount=2, slideBudget=1)


def test_ppt_omitted_slide_references_are_still_verified():
    data, current, _ = fixture()
    position = data.rfind(record(0x03F3, struct.pack("<IIIII", 3, 0, 0, 102, 0)))
    assert position >= 0
    struct.pack_into("<H", data, position, 1)
    with pytest.raises(DocumentError) as error:
        slide_metadata(data, current, max_slides=1)
    assert error.value.code == "DOCUMENT_PAGE_MAPPING_UNAVAILABLE"


def test_ppt_untruncated_metadata_keeps_verified_order_without_loss_notice():
    data, current, _ = fixture()
    result = slide_metadata(data, current, max_slides=2)
    assert result["slideCount"] == 2 and result["truncatedSlideCount"] == 0
    assert result["pageMapping"] == "source-order-verified"
    assert "knownLosses" not in result and result["hiddenSlides"] == [2]
