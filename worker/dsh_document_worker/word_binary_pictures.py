from collections.abc import Mapping
from hashlib import sha256
import struct
import zlib

from .errors import DocumentError


class BinaryPictureError(ValueError):
    def __init__(self, message, offset=0, *, reason="malformed"):
        super().__init__(message)
        self.offset, self.stream, self.reason = offset, "Data", reason


_LIMITS = {
    "maxWordPictureDataBytes": 100 * 1024**2,
    "maxWordPictureBytes": 16 * 1024**2,
    "maxWordPictureRecords": 128,
    "maxWordPictureDepth": 2,
    "maxWordPicturePngChunks": 1024,
    "maxWordPicturePixels": 16 * 1024**2,
    "maxWordPictureBitmapBytes": 64 * 1024**2,
}
_INLINE_BLIP_PROPERTIES = {0x0104, 0x010F, 0x0186, 0x01C5, 0x0545, 0x0585, 0x05C5, 0x0605}


def _range(start, end):
    return dict(offset=start, endExclusive=end, byteLength=end - start)


def _budget(condition, name):
    if condition:
        raise DocumentError("DOCUMENT_TOO_LARGE", f"Word picture exceeds {name} budget.")


def decode_picf_png(data: bytes, offset: int, config=None):
    if type(data) is not bytes:
        raise BinaryPictureError("Word picture Data stream must be immutable bytes.")
    if type(offset) is not int or offset < 0 or offset >= len(data):
        raise BinaryPictureError("Word picture offset must be an integer inside Data.")
    if config is None:
        config = {}
    if not isinstance(config, Mapping):
        raise BinaryPictureError("Word picture configuration must be a mapping.")
    limits = {key: config.get(key, default) for key, default in _LIMITS.items()}
    if any(type(value) is not int or value <= 0 for value in limits.values()):
        raise BinaryPictureError("Word picture budgets must be positive integers.")
    _budget(len(data) > limits["maxWordPictureDataBytes"], "Data bytes")

    def require(start, size, end):
        if start < offset or size < 0 or start + size > end:
            raise BinaryPictureError("Word picture structure exceeds its enclosing byte range.", start)

    require(offset, 68, len(data))
    lcb, header_size, mm = struct.unpack_from("<iHh", data, offset)
    if lcb < 68:
        raise BinaryPictureError("PICF length is shorter than its header.", offset)
    require(offset, lcb, len(data))
    _budget(lcb > limits["maxWordPictureBytes"], "PICF bytes")
    if header_size != 68:
        raise BinaryPictureError("PICF cbHeader must be 68.", offset + 4)
    if mm != 0x64:
        raise BinaryPictureError("PICF storage format has no verified PNG decoder.", offset + 6, reason="unsupported")
    end = offset + lcb
    record_count = 0

    def record(start, parent_end, depth):
        nonlocal record_count
        _budget(depth > limits["maxWordPictureDepth"], "OfficeArt depth")
        record_count += 1
        _budget(record_count > limits["maxWordPictureRecords"], "OfficeArt record count")
        require(start, 8, parent_end)
        version_instance, kind, length = struct.unpack_from("<HHI", data, start)
        require(start + 8, length, parent_end)
        return dict(**_range(start, start + 8 + length), recVer=version_instance & 15,
                    recInstance=version_instance >> 4, recType=kind, recLen=length)

    shape = record(offset + 68, end, 1)
    if (shape["recVer"], shape["recInstance"], shape["recType"]) != (15, 0, 0xF004):
        raise BinaryPictureError("PICF has no supported inline shape container.", shape["offset"], reason="unsupported")
    children, cursor = [], shape["offset"] + 8
    while cursor < shape["endExclusive"]:
        child = record(cursor, shape["endExclusive"], 2)
        kind, version, count, size = (child[key] for key in ("recType", "recVer", "recInstance", "recLen"))
        if kind == 0xF00A:
            if (version, count, size) != (2, 75, 8):
                raise BinaryPictureError("Inline shape is not a verified picture-frame FSP.", cursor, reason="unsupported")
        elif kind in (0xF00B, 0xF122):
            if version != 3 or count * 6 > size:
                raise BinaryPictureError("OfficeArt property table header or length is invalid.", cursor)
            complex_size = 0
            ignored_blips = []
            for i in range(count):
                opid, value = struct.unpack_from("<HI", data, cursor + 8 + i * 6)
                if opid & 0x3FFF in _INLINE_BLIP_PROPERTIES:
                    ignored_blips.append(dict(propertyId=opid & 0x3FFF, flagsIgnored=True, operandIgnored=True))
                elif opid & 0x8000:
                    complex_size += value
            if count * 6 + complex_size != size:
                raise BinaryPictureError("OfficeArt complex properties do not close within their record.", cursor)
            child["inlineBlipProperties"] = ignored_blips
        elif kind == 0xF010:
            if (version, count, size) != (0, 0, 4):
                raise BinaryPictureError("DOC client anchor profile is unsupported.", cursor, reason="unsupported")
        else:
            raise BinaryPictureError("Inline shape child has no verified decoder (nested containers included).", cursor, reason="unsupported")
        children.append(child)
        cursor = child["endExclusive"]
    kinds = [child["recType"] for child in children]
    if kinds not in ([0xF00A, 0xF00B], [0xF00A, 0xF00B, 0xF122],
                     [0xF00A, 0xF00B, 0xF010], [0xF00A, 0xF00B, 0xF122, 0xF010]):
        raise BinaryPictureError("Inline shape record order or multiplicity is unsupported.", shape["offset"], reason="unsupported")
    shape["children"] = children

    fbse = record(shape["endExclusive"], end, 1)
    cursor = fbse["offset"]
    if (fbse["recVer"], fbse["recInstance"], fbse["recType"]) != (2, 6, 0xF007):
        raise BinaryPictureError("Inline picture requires an embedded PNG FBSE.", cursor, reason="unsupported")
    if fbse["endExclusive"] != end:
        raise BinaryPictureError("PICF must contain exactly one FBSE with no trailing records.", fbse["endExclusive"], reason="unsupported")
    require(cursor + 8, 36, end)
    win, mac = data[cursor + 8:cursor + 10]
    tag, size, references, delay = struct.unpack_from("<HIII", data, cursor + 26)
    name_size = data[cursor + 41]
    if (win, mac) != (6, 6):
        raise BinaryPictureError("FBSE platform types are not both PNG.", cursor + 8, reason="unsupported")
    if name_size % 2 or name_size > 254:
        raise BinaryPictureError("FBSE name length is invalid.", cursor + 41)
    require(cursor + 44, name_size, end)
    if name_size and data[cursor + 44 + name_size - 2:cursor + 44 + name_size] != b"\0\0":
        raise BinaryPictureError("FBSE name is not null terminated.", cursor + 44)
    if not size:
        raise BinaryPictureError("FBSE has no embedded BLIP.", cursor + 28, reason="unsupported")
    if 36 + name_size + size != fbse["recLen"]:
        raise BinaryPictureError("FBSE size does not match its embedded BLIP extent.", cursor + 28)
    fbse.update(btWin32=win, btMacOS=mac, uid=data[cursor + 10:cursor + 26].hex(),
                tag=tag, blipSize=size, cRef=references, foDelay=delay,
                foDelayIgnored=True, cbName=name_size)
    blip = record(cursor + 44 + name_size, end, 2)
    if blip["recType"] != 0xF01E or blip["recVer"] != 0 or blip["recInstance"] not in (0x6E0, 0x6E1):
        raise BinaryPictureError("Embedded BLIP has no verified PNG profile.", blip["offset"], reason="unsupported")
    if blip["byteLength"] != size or blip["endExclusive"] != end:
        raise BinaryPictureError("Embedded BLIP does not close at its FBSE boundary.", blip["offset"])
    uid_size = 16 if blip["recInstance"] == 0x6E0 else 32
    require(blip["offset"] + 8, uid_size + 1, end)
    payload_start = blip["offset"] + 8 + uid_size + 1
    blip.update(uidLength=uid_size, uid1=data[blip["offset"] + 8:blip["offset"] + 24].hex(),
                uid2=data[blip["offset"] + 24:blip["offset"] + 40].hex() if uid_size == 32 else None,
                tag=data[payload_start - 1])
    png = _png(data, payload_start, end, limits)
    payload = data[payload_start:end]
    return dict(payload=payload, sha256=sha256(payload).hexdigest(), width=png["width"], height=png["height"],
                mediaType="image/png", profile="picf-mm-shape-single-fbse-png-rgb8-v1",
                ranges=dict(picf=_range(offset, end), picfHeader=_range(offset, offset + 68),
                            officeArt=_range(offset + 68, end), shape=_range(shape["offset"], shape["endExclusive"]),
                            fbse=_range(fbse["offset"], end), blip=_range(blip["offset"], end),
                            png=_range(payload_start, end)),
                picf=dict(offset=offset, lcb=lcb, cbHeader=header_size, mm=mm),
                shape=shape, fbse=fbse, blip=blip, png=png, officeArtRecordCount=record_count)


def _png(data, start, end, limits):
    def fail(message, location):
        raise BinaryPictureError(message, location)

    if data[start:min(start + 8, end)] != b"\x89PNG\r\n\x1a\n":
        fail("Embedded BLIP payload is not a PNG at its declared start.", start)
    cursor, chunks, idats, seen, idat_closed = start + 8, [], [], set(), False
    width = height = expected = 0
    while cursor < end:
        _budget(len(chunks) >= limits["maxWordPicturePngChunks"], "PNG chunk count")
        if cursor + 12 > end:
            fail("PNG chunk header or CRC is truncated.", cursor)
        length = struct.unpack_from(">I", data, cursor)[0]
        kind, chunk_end = data[cursor + 4:cursor + 8], cursor + 12 + length
        if length > 0x7FFFFFFF or chunk_end > end:
            fail("PNG chunk exceeds its BLIP boundary.", cursor)
        if zlib.crc32(memoryview(data)[cursor + 4:chunk_end - 4]) != struct.unpack_from(">I", data, chunk_end - 4)[0]:
            fail("PNG chunk CRC is invalid.", cursor)
        if kind not in (b"IHDR", b"sRGB", b"pHYs", b"IDAT", b"IEND"):
            raise BinaryPictureError("PNG chunk is outside the verified static RGB8 profile.", cursor, reason="unsupported")
        if not chunks and kind != b"IHDR":
            fail("PNG must begin with IHDR.", cursor)
        if kind != b"IDAT" and kind in seen:
            fail("PNG contains a duplicate singleton chunk.", cursor)
        if kind == b"IHDR":
            if chunks or length != 13:
                fail("PNG IHDR order or size is invalid.", cursor)
            width, height, depth, colour, compression, filtering, interlace = struct.unpack_from(">IIBBBBB", data, cursor + 8)
            if not 0 < width <= 0x7FFFFFFF or not 0 < height <= 0x7FFFFFFF:
                fail("PNG dimensions are invalid.", cursor)
            if (depth, colour, compression, filtering, interlace) != (8, 2, 0, 0, 0):
                raise BinaryPictureError("PNG requires non-interlaced RGB8 with standard compression and filtering.", cursor, reason="unsupported")
            _budget(width * height > limits["maxWordPicturePixels"], "PNG pixel count")
            expected = (width * 3 + 1) * height
            _budget(expected > limits["maxWordPictureBitmapBytes"], "PNG bitmap bytes")
        elif kind == b"IDAT":
            if idat_closed:
                fail("PNG IDAT chunks are not consecutive.", cursor)
            idats.append((cursor + 8, cursor + 8 + length))
        elif kind == b"IEND":
            if length or not idats or chunk_end != end:
                fail("PNG IEND is invalid or does not close the BLIP payload.", cursor)
        else:
            if idats:
                fail("PNG metadata must precede IDAT in this profile.", cursor)
            if kind == b"sRGB" and (length != 1 or data[cursor + 8] > 3):
                fail("PNG sRGB chunk is invalid.", cursor)
            if kind == b"pHYs" and (length != 9 or data[cursor + 16] > 1):
                fail("PNG pHYs chunk is invalid.", cursor)
        if idats and kind != b"IDAT":
            idat_closed = True
        chunks.append(dict(**_range(cursor, chunk_end), chunkType=kind.decode("ascii"), dataBytes=length))
        seen.add(kind)
        cursor = chunk_end
    if not chunks or chunks[-1]["chunkType"] != "IEND":
        fail("PNG is missing IEND.", end)
    decoder, total, stride = zlib.decompressobj(), 0, width * 3 + 1
    try:
        for a, b in idats:
            pending = memoryview(data)[a:b]
            while pending:
                if decoder.eof:
                    fail("PNG has data after its zlib stream.", a)
                output = decoder.decompress(pending, min(65536, expected - total + 1))
                if total + len(output) > expected:
                    fail("PNG inflated bytes exceed declared scanlines.", a)
                first_filter = (-total) % stride
                if any(output[index] > 4 for index in range(first_filter, len(output), stride)):
                    fail("PNG scanline filter is invalid.", a)
                total += len(output)
                if decoder.unused_data:
                    fail("PNG zlib stream contains trailing bytes.", a)
                pending = decoder.unconsumed_tail
        if not decoder.eof or total != expected:
            fail("PNG zlib data is truncated or disagrees with its dimensions.", start)
    except zlib.error as exc:
        raise BinaryPictureError("PNG IDAT compression is invalid.", start) from exc
    return dict(width=width, height=height, bitDepth=8, colourType=2, interlace=0,
                inflatedScanlineBytes=total, crcVerified=True, zlibVerified=True, chunks=chunks)
