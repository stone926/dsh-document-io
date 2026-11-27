from hashlib import sha256
from pathlib import Path
import struct
import sys
import zlib

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from dsh_document_worker.errors import DocumentError
from dsh_document_worker.word_binary_pictures import BinaryPictureError, decode_picf_png


def chunk(kind, body):
    return struct.pack(">I", len(body)) + kind + body + struct.pack(">I", zlib.crc32(kind + body))


def png(width=2, height=3, *, raw=None, compressed=None, extra=(), header=None, trailing=b""):
    if header is None:
        header = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    if raw is None:
        raw = (b"\0" + b"\x17\x8b\x42" * width) * height
    if compressed is None:
        compressed = zlib.compress(raw)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header)
            + b"".join(chunk(kind, body) for kind, body in extra)
            + chunk(b"IDAT", compressed) + chunk(b"IEND", b"") + trailing)


def record(kind, version, instance, body):
    return struct.pack("<HHI", instance * 16 + version, kind, len(body)) + body


def picture(payload=None, *, uid_count=1, name=b"", children=None, extra=b"", delay=0xFFFFFFF0):
    if payload is None:
        payload = png()
    if children is None:
        children = [record(0xF00A, 2, 75, struct.pack("<II", 1025, 0xA00)),
                    record(0xF00B, 3, 1, struct.pack("<HI", 0x4104, 1)),
                    record(0xF122, 3, 1, struct.pack("<HI", 0x8001, 4) + b"meta"),
                    record(0xF010, 0, 0, struct.pack("<i", -1))]
    shape = record(0xF004, 15, 0, b"".join(children))
    blip = record(0xF01E, 0, 0x6DF + uid_count, bytes(range(16 * uid_count)) + b"\xff" + payload)
    fbse_body = (b"\x06\x06" + b"B" * 16 + struct.pack("<HIII", 255, len(blip), 2, delay)
                 + bytes((0, len(name), 0, 0)) + name + blip)
    fbse = record(0xF007, 2, 6, fbse_body)
    head = struct.pack("<iHh", 68 + len(shape) + len(fbse) + len(extra), 68, 100) + b"\0" * 60
    locations = dict(shape=68, fsp=76, primary=76 + len(children[0]),
                     fbse=68 + len(shape), blip=68 + len(shape) + 44 + len(name),
                     png=68 + len(shape) + 44 + len(name) + 8 + 16 * uid_count + 1)
    return head + shape + fbse + extra, locations


def patch(data, offset, fmt, value):
    result = bytearray(data)
    struct.pack_into(fmt, result, offset, value)
    return bytes(result)


def test_exact_payload_and_auditable_absolute_ranges():
    payload = png(extra=((b"sRGB", b"\0"), (b"pHYs", struct.pack(">IIB", 3780, 3780, 1))))
    data, positions = picture(payload)
    prefix, suffix = b"prefix with PNG \x89PNG\r\n\x1a\n", b"unrelated suffix"
    result = decode_picf_png(prefix + data + suffix, len(prefix))
    assert result["payload"] == payload
    assert result["sha256"] == sha256(payload).hexdigest()
    assert (result["width"], result["height"]) == (2, 3)
    assert result["ranges"]["picf"] == dict(offset=len(prefix), endExclusive=len(prefix) + len(data), byteLength=len(data))
    assert result["ranges"]["png"]["offset"] == len(prefix) + positions["png"]
    assert result["ranges"]["png"]["endExclusive"] == len(prefix) + len(data)
    assert result["png"]["inflatedScanlineBytes"] == 21
    assert result["png"]["crcVerified"] and result["png"]["zlibVerified"]
    assert result["officeArtRecordCount"] == 7
    assert all(result["ranges"][key]["offset"] >= len(prefix) for key in result["ranges"])


@pytest.mark.parametrize("uid_count", [1, 2])
def test_uid_variants_and_fbse_name_are_structural_not_signature_search(uid_count):
    payload = png()
    name = "x\0".encode("utf-16le")
    data, positions = picture(payload, uid_count=uid_count, name=name)
    result = decode_picf_png(data, 0)
    assert result["payload"] == payload
    assert result["blip"]["uidLength"] == uid_count * 16
    assert result["blip"]["uid1"] == bytes(range(16)).hex()
    assert result["blip"]["uid2"] == (bytes(range(16, 32)).hex() if uid_count == 2 else None)
    assert result["ranges"]["png"]["offset"] == positions["png"]
    assert result["fbse"]["foDelayIgnored"] is True
    assert result["fbse"]["foDelay"] == 0xFFFFFFF0


def test_one_explicit_offset_does_not_assume_repeated_pictures_or_adjacency():
    a, _ = picture(png(1, 1))
    b, _ = picture(png(3, 2))
    gap = b"not a picture" * 10
    data = a + gap + b
    assert decode_picf_png(data, 0)["width"] == 1
    assert decode_picf_png(data, len(a) + len(gap))["width"] == 3
    with pytest.raises(BinaryPictureError):
        decode_picf_png(data, len(a))


@pytest.mark.parametrize("offset", [None, True, False, 0.0, "0", -1, 2**100])
def test_invalid_offset_types_and_ranges(offset):
    with pytest.raises(BinaryPictureError):
        decode_picf_png(picture()[0], offset)


def test_end_offset_and_mutable_input_are_rejected():
    data, _ = picture()
    with pytest.raises(BinaryPictureError):
        decode_picf_png(data, len(data))
    with pytest.raises(BinaryPictureError):
        decode_picf_png(bytearray(data), 0)


@pytest.mark.parametrize("config", [[], 1, {"maxWordPictureBytes": True}, {"maxWordPictureBytes": 0}, {"maxWordPictureBytes": -1}, {"maxWordPictureDepth": 1.5}])
def test_invalid_budget_configuration(config):
    with pytest.raises(BinaryPictureError):
        decode_picf_png(picture()[0], 0, config)


@pytest.mark.parametrize("key,value", [("maxWordPictureDataBytes", 10), ("maxWordPictureBytes", 100),
                                     ("maxWordPictureRecords", 6), ("maxWordPictureDepth", 1),
                                     ("maxWordPicturePngChunks", 2), ("maxWordPicturePixels", 5),
                                     ("maxWordPictureBitmapBytes", 20)])
def test_independent_resource_budgets(key, value):
    with pytest.raises(DocumentError) as caught:
        decode_picf_png(picture()[0], 0, {key: value})
    assert caught.value.code == "DOCUMENT_TOO_LARGE"


def test_exact_budget_boundaries_are_inclusive():
    data, _ = picture()
    result = decode_picf_png(data, 0, dict(maxWordPictureDataBytes=len(data), maxWordPictureBytes=len(data),
                            maxWordPictureRecords=7, maxWordPictureDepth=2, maxWordPicturePngChunks=3,
                            maxWordPicturePixels=6, maxWordPictureBitmapBytes=21))
    assert result["payload"] == png()


@pytest.mark.parametrize("field,fmt,value", [(0, "<i", -1), (0, "<i", 67), (0, "<i", 0x7FFFFFFF),
                                           (4, "<H", 69), (6, "<h", 102)])
def test_invalid_picf_headers(field, fmt, value):
    with pytest.raises(BinaryPictureError):
        decode_picf_png(patch(picture()[0], field, fmt, value), 0)


@pytest.mark.parametrize("size", [0, 1, 67])
def test_truncated_picf_header(size):
    with pytest.raises(BinaryPictureError):
        decode_picf_png(picture()[0][:size], 0)


def test_child_length_cannot_overlap_the_following_fbse():
    data, positions = picture()
    bad = patch(data, positions["fsp"] + 4, "<I", len(data))
    with pytest.raises(BinaryPictureError, match="enclosing byte range"):
        decode_picf_png(bad, 0)


def test_declared_shape_length_cannot_steal_a_neighboring_picf():
    data, positions = picture()
    bad = patch(data, positions["shape"] + 4, "<I", len(data) * 2)
    with pytest.raises(BinaryPictureError, match="enclosing byte range"):
        decode_picf_png(bad + data, 0)


def test_unknown_or_nested_shape_record_is_explicitly_unsupported():
    data, positions = picture()
    bad = patch(data, positions["primary"] + 2, "<H", 0xF004)
    bad = patch(bad, positions["primary"], "<H", 15)
    with pytest.raises(BinaryPictureError) as caught:
        decode_picf_png(bad, 0)
    assert caught.value.reason == "unsupported"


def test_duplicate_shape_members_and_property_overlaps_are_rejected():
    fsp = record(0xF00A, 2, 75, b"\0" * 8)
    primary = record(0xF00B, 3, 0, b"")
    data, _ = picture(children=[fsp, primary, primary])
    with pytest.raises(BinaryPictureError, match="multiplicity"):
        decode_picf_png(data, 0)
    data, positions = picture()
    bad = patch(data, positions["primary"] + 8, "<H", 0x8001)
    with pytest.raises(BinaryPictureError, match="complex properties"):
        decode_picf_png(bad, 0)


@pytest.mark.parametrize("property_id", [0x0104, 0x010F, 0x0186, 0x01C5, 0x0545, 0x0585, 0x05C5, 0x0605])
@pytest.mark.parametrize("flags", [0, 0x4000, 0x8000, 0xC000])
def test_inline_blip_flags_and_operand_are_ignored_without_consuming_complex_bytes(property_id, flags):
    data, positions = picture()
    data = patch(data, positions["primary"] + 8, "<H", property_id | flags)
    data = patch(data, positions["primary"] + 10, "<I", 0xFFFFFFFF)
    result = decode_picf_png(data, 0)
    assert result["payload"] == png()
    assert result["shape"]["children"][1]["inlineBlipProperties"] == [
        dict(propertyId=property_id, flagsIgnored=True, operandIgnored=True)]


def test_non_blip_complex_metadata_still_requires_its_exact_declared_length():
    data, positions = picture()
    tertiary = positions["primary"] + 14
    for length in (3, 5, 0xFFFFFFFF):
        with pytest.raises(BinaryPictureError, match="complex properties"):
            decode_picf_png(patch(data, tertiary + 10, "<I", length), 0)


@pytest.mark.parametrize("relative,fmt,value", [(0, "<H", 0x60), (8, "<B", 5), (28, "<I", 1),
                                              (28, "<I", 0), (41, "<B", 1), (41, "<B", 254)])
def test_invalid_or_unsupported_fbse(relative, fmt, value):
    data, positions = picture()
    with pytest.raises(BinaryPictureError):
        decode_picf_png(patch(data, positions["fbse"] + relative, fmt, value), 0)


def test_fbse_name_must_end_with_utf16_null():
    data, _ = picture(name=b"x\0y\0")
    with pytest.raises(BinaryPictureError, match="null terminated"):
        decode_picf_png(data, 0)


def test_extra_picf_record_cannot_be_silently_selected_or_ignored():
    data, _ = picture(extra=record(0xF007, 2, 6, b"\0" * 36))
    with pytest.raises(BinaryPictureError, match="exactly one FBSE"):
        decode_picf_png(data, 0)


@pytest.mark.parametrize("relative,fmt,value", [(0, "<H", 0x6E20), (2, "<H", 0xF01D), (4, "<I", 16), (4, "<I", 0xFFFFFFFF)])
def test_bad_blip_headers_do_not_trigger_png_search(relative, fmt, value):
    data, positions = picture()
    with pytest.raises(BinaryPictureError):
        decode_picf_png(patch(data, positions["blip"] + relative, fmt, value), 0)


def test_png_must_start_at_structurally_computed_payload_offset():
    data, _ = picture(b"garbage" + png())
    with pytest.raises(BinaryPictureError, match="declared start"):
        decode_picf_png(data, 0)


def test_png_crc_chunk_length_and_exact_end_are_verified():
    payload = bytearray(png())
    payload[20] ^= 1
    with pytest.raises(BinaryPictureError, match="CRC"):
        decode_picf_png(picture(bytes(payload))[0], 0)
    with pytest.raises(BinaryPictureError, match="BLIP boundary"):
        decode_picf_png(picture(patch(png(), 8, ">I", 0x7FFFFFFF))[0], 0)
    with pytest.raises(BinaryPictureError, match="close"):
        decode_picf_png(picture(png(trailing=png()))[0], 0)
    with pytest.raises(BinaryPictureError, match="missing IEND"):
        decode_picf_png(picture(png()[:-12])[0], 0)


@pytest.mark.parametrize("payload", [png(raw=b"\0"), png(raw=b"\0" * 22), png(raw=b"\5" + b"\0" * 20),
                                  png(compressed=b"not zlib"), png(compressed=zlib.compress(b"\0" * 21)[:-1]),
                                  png(compressed=zlib.compress(b"\0" * 21) + b"junk")])
def test_crc_correct_but_invalid_pixel_streams_are_rejected(payload):
    with pytest.raises(BinaryPictureError):
        decode_picf_png(picture(payload)[0], 0)


def test_inflate_bomb_is_bounded_by_declared_scanline_count():
    data, _ = picture(png(1, 1, raw=b"\0" * 1_000_000))
    with pytest.raises(BinaryPictureError, match="exceed declared scanlines"):
        decode_picf_png(data, 0)


@pytest.mark.parametrize("width,height", [(0, 1), (1, 0), (0x80000000, 1)])
def test_invalid_dimensions_are_rejected_before_inflate(width, height):
    header = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    with pytest.raises(BinaryPictureError, match="dimensions"):
        decode_picf_png(picture(png(header=header))[0], 0)


def test_bitmap_and_pixel_budget_are_checked_before_zlib():
    header = struct.pack(">IIBBBBB", 100_000, 100_000, 8, 2, 0, 0, 0)
    data, _ = picture(png(header=header, compressed=b"invalid"))
    with pytest.raises(DocumentError):
        decode_picf_png(data, 0)


@pytest.mark.parametrize("header", [struct.pack(">IIBBBBB", 2, 3, 8, 2, 0, 0, 1),
                                    struct.pack(">IIBBBBB", 2, 3, 8, 0, 0, 0, 0)])
def test_other_png_profiles_are_explicitly_unsupported(header):
    with pytest.raises(BinaryPictureError) as caught:
        decode_picf_png(picture(png(header=header))[0], 0)
    assert caught.value.reason == "unsupported"


def test_animation_unknown_chunks_and_repeated_metadata_are_rejected():
    for extra in [((b"acTL", struct.pack(">II", 1, 0)),), ((b"zzZZ", b""),),
                  ((b"sRGB", b"\0"), (b"sRGB", b"\0"))]:
        with pytest.raises(BinaryPictureError):
            decode_picf_png(picture(png(extra=extra))[0], 0)


def test_multiple_consecutive_idats_share_one_zlib_stream():
    compressed = zlib.compress(b"\0" * 21)
    payload = (png()[:33] + chunk(b"IDAT", compressed[:3]) + chunk(b"IDAT", compressed[3:])
               + chunk(b"IEND", b""))
    assert decode_picf_png(picture(payload)[0], 0)["payload"] == payload


def test_scanline_filter_validation_crosses_inflate_output_boundaries():
    width = 22_000
    raw = b"\0" * (width * 3 + 1) + b"\5" + b"\0" * (width * 3)
    with pytest.raises(BinaryPictureError, match="filter"):
        decode_picf_png(picture(png(width, 2, raw=raw))[0], 0)
