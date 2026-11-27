import struct


def word(pieces, *, parts=None, version=0xC1):
    pairs = {0xC1: 93, 0xD9: 108, 0x101: 136, 0x10C: 164, 0x112: 183}[version]
    new_words = {0xC1: 0, 0xD9: 2, 0x101: 2, 0x10C: 2, 0x112: 5}[version]
    document = bytearray(2048)
    struct.pack_into("<HH", document, 0, 0xA5EC, 0xC1)
    struct.pack_into("<H", document, 32, 14)
    struct.pack_into("<H", document, 62, 22)
    struct.pack_into("<H", document, 152, pairs)
    struct.pack_into("<H", document, 154 + pairs * 8, new_words)
    if new_words:
        struct.pack_into("<H", document, 156 + pairs * 8, version)
    cps, descriptors, location = [0], [], 2048
    for text, compressed in pieces:
        encoded = text.encode("latin1" if compressed else "utf-16-le")
        document.extend(encoded)
        fc = (location * 2) | 0x40000000 if compressed else location
        descriptors.append(struct.pack("<HIH", 0, fc, 0))
        cps.append(cps[-1] + len(text))
        location += len(encoded)
    plc = struct.pack(f"<{len(cps)}I", *cps) + b"".join(descriptors)
    table = bytearray(b"\x02" + struct.pack("<I", len(plc)) + plc)
    struct.pack_into("<II", document, 154 + 33 * 8, 0, len(table))
    for index, value in (parts or {}).items():
        struct.pack_into("<II", document, 154 + index * 8, len(table), len(value))
        table.extend(value)
    return document, table
