from io import BytesIO
import json

from PIL import Image, ImageOps

from . import DEFAULT_MAX_IMAGE_BYTES
from .errors import DocumentError
from .exhaustion import handling_memory_exhaustion

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
PICTURE_MANIFEST = "picture-resources.json"
MAX_PICTURES = 10000
MAX_SOURCE_IMAGE_BYTES = 32 * 1024**2
CROP_UNITS = 100000
RASTER_FORMATS = frozenset({"PNG", "JPEG", "GIF", "WEBP", "BMP", "TIFF"})
METAFILE_FORMATS = frozenset({"WMF", "EMF"})
PNG_COMPRESS_LEVEL = 3
MAX_SHRINK_STEPS = 12
SHRINK_FACTOR = 0.8
MIN_SHRUNK_EDGE = 64
TOTAL_BUDGET_REASON = "embedded-image-total-byte-budget"
MANIFEST_RESERVE_REASON = "embedded-image-format-not-supported"


def source_crop(element):
    rectangle = element.find(P + "blipFill/" + A + "srcRect")
    if rectangle is None:
        return None
    try:
        sides = tuple(max(0, int(rectangle.get(side, "0"))) / CROP_UNITS for side in ("l", "t", "r", "b"))
    except ValueError:
        return None
    if not any(sides) or sides[0] + sides[2] >= 1 or sides[1] + sides[3] >= 1:
        return None
    return sides


def _limits(config):
    max_bytes = config.get("maxImageBytes", DEFAULT_MAX_IMAGE_BYTES)
    return max_bytes, config.get("maxImagePixels", 16_777_216), config.get("maxImageDimension", 8192)


def _encode(image, max_bytes):
    for _ in range(MAX_SHRINK_STEPS):
        target = BytesIO()
        image.save(target, format="PNG", compress_level=PNG_COMPRESS_LEVEL)
        if target.tell() <= max_bytes:
            return target.getvalue(), image.width, image.height
        if min(image.size) <= MIN_SHRUNK_EDGE:
            return None
        image = image.resize((max(1, int(image.width * SHRINK_FACTOR)), max(1, int(image.height * SHRINK_FACTOR))))
    return None


def picture_png(blob, config, crop=None):
    max_bytes, max_pixels, max_dimension = _limits(config)
    if len(blob) > min(MAX_SOURCE_IMAGE_BYTES, max_bytes * 4):
        return None, "embedded-image-byte-budget"
    try:
        with Image.open(BytesIO(blob)) as probe:
            width, height = probe.size
            source_format = probe.format
            if width < 1 or height < 1 or width * height > max_pixels:
                return None, "embedded-image-pixel-budget"
            if source_format not in RASTER_FORMATS and source_format not in METAFILE_FORMATS:
                return None, "embedded-image-format-not-supported"
            if (source_format == "PNG" and crop is None and len(blob) <= max_bytes
                    and max(width, height) <= max_dimension and getattr(probe, "n_frames", 1) == 1):
                probe.verify()
                with Image.open(BytesIO(blob)) as decoded:
                    decoded.load()
                return (bytes(blob), width, height), None
        with Image.open(BytesIO(blob)) as original:
            original.load()
            oriented = ImageOps.exif_transpose(original)
            transparent = "A" in oriented.getbands() or "transparency" in oriented.info
            image = oriented.convert("RGBA" if transparent else "RGB")
    except (OSError, ValueError, SyntaxError, NotImplementedError, Image.DecompressionBombError):
        if handling_memory_exhaustion():
            raise
        return None, "embedded-image-invalid"
    try:
        if crop is not None:
            left, top = round(image.width * crop[0]), round(image.height * crop[1])
            right, bottom = round(image.width * (1 - crop[2])), round(image.height * (1 - crop[3]))
            if right > left and bottom > top:
                image = image.crop((left, top, right, bottom))
        if max(image.size) > max_dimension:
            scale = max_dimension / max(image.size)
            image = image.resize((max(1, int(image.width * scale)), max(1, int(image.height * scale))))
        encoded = _encode(image, max_bytes)
    except (OSError, ValueError, SyntaxError, NotImplementedError, Image.DecompressionBombError):
        if handling_memory_exhaustion():
            raise
        return None, "embedded-image-invalid"
    return (encoded, None) if encoded else (None, "embedded-image-byte-budget")


class PictureStore:

    def __init__(self, output, config):
        self.output = output
        self.config = config
        self.entries = []
        self._pending = {}

    def add(self, blob, crop=None):
        index = len(self.entries)
        if index >= MAX_PICTURES:
            raise DocumentError("DOCUMENT_TOO_LARGE", "Picture inventory exceeds its object budget.", "parse")
        if blob is None:
            entry = dict(pictureIndex=index, reason="embedded-image-unavailable")
        else:
            self._pending.setdefault((blob, crop), []).append(index)
            entry = dict(pictureIndex=index, reason=MANIFEST_RESERVE_REASON)
        self.entries.append(entry)

    def write_manifest(self, max_bytes):
        def encode(entry):
            return json.dumps(entry, ensure_ascii=True, separators=(",", ":")).encode("ascii")

        encoded = [encode(entry) for entry in self.entries]
        used = 2 + max(0, len(encoded) - 1) + sum(map(len, encoded))
        for (blob, crop), indexes in self._pending.items():
            if used < max_bytes:
                image, reason = picture_png(blob, self.config, crop)
            else:
                image, reason = None, TOTAL_BUDGET_REASON
            previous_size = sum(len(encoded[index]) for index in indexes)
            if image is not None:
                payload, width, height = image
                name = f"picture-{indexes[0]:05d}.png"
                entries = [encode(dict(pictureIndex=index, evidenceKind="embedded-asset", artifact=name,
                                       width=width, height=height)) for index in indexes]
                extra = len(payload) + sum(map(len, entries)) - previous_size
                if used + extra <= max_bytes:
                    (self.output / name).write_bytes(payload)
                    used += extra
                    for index, entry in zip(indexes, entries):
                        encoded[index] = entry
                    continue
                reason = TOTAL_BUDGET_REASON
            for index in indexes:
                skipped = encode(dict(pictureIndex=index, reason=reason))
                used += len(skipped) - len(encoded[index])
                encoded[index] = skipped
        if used > max_bytes:
            raise DocumentError("DOCUMENT_TOO_LARGE", "Picture manifest exceeds the remaining artifact byte budget.", "parse")
        (self.output / PICTURE_MANIFEST).write_bytes(b"[" + b",".join(encoded) + b"]")
        return PICTURE_MANIFEST
