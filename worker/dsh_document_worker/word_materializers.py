from __future__ import annotations

from copy import deepcopy
from io import BytesIO
import hashlib
import math
import struct

from defusedxml import ElementTree as ET
from defusedxml.common import DefusedXmlException
from .symbol_maps import SYMBOL_MAP_SHA256, SYMBOL_MAP_VERSION, is_pua, symbol_marker
from .omml_latex import M_NAMES, PROPS, W_NAMES, WORD_PROPS, VERSION as OMML_LATEX_VERSION, parse_omml, render_omml
from .errors import DocumentError
from . import DEFAULT_MAX_IMAGE_BYTES
from .exhaustion import handling_memory_exhaustion

WORD_METAFILE_POLICY = "word-metafile-300dpi-min256-v1"
WORD_METAFILE_DPI = 300
WORD_METAFILE_MIN_LONG_EDGE = 256
WORD_STANDARD_WMF_POLICY = "word-standard-wmf-window-1024-v1"


def _standard_wmf(data, config):
    if len(data) < 18 or data[:4] not in (b"\x01\x00\x09\x00", b"\x02\x00\x09\x00"):
        return None
    typ, header, version, words, objects, max_record, parameters = struct.unpack_from("<HHHIHIH", data)
    if version not in (0x100,0x300) or words < 12 or words*2 > len(data) or parameters or max_record < 3:
        raise ValueError("Standard WMF header is inconsistent.")
    trailing_padding=len(data)-words*2
    if trailing_padding > 1024*1024 or any(memoryview(data)[words*2:]):
        raise ValueError("Standard WMF has unverified trailing data.")
    data=data[:words*2]
    pos, records, actual_max, origin, extent, ended = 18, 0, 0, None, None, False
    mapping = {0x03,0x0D,0x0E,0x0F,0x10,0x11,0x12,0x27,0x49}
    preamble = {0x02,0x06,0x01,0x2E,0xFC,0x2D,0x26,0x0B,0x0C}
    canonical = {0x00:0x0000,0x0B:0x020B,0x0C:0x020C,0x26:0x0626}
    while pos < len(data):
        if pos+6 > len(data):
            raise ValueError("Standard WMF record is truncated.")
        size, function = struct.unpack_from("<IH",data,pos)
        opcode=function & 0xFF
        records += 1
        if records > 100000 or size < 3 or pos+size*2 > len(data):
            raise ValueError("Standard WMF record bounds are invalid.")
        actual_max=max(actual_max,size)
        if opcode in mapping:
            raise ValueError("Standard WMF mapping changes have no verified frame.")
        if opcode in canonical and function != canonical[opcode]:
            raise ValueError("Standard WMF framing or escape record has a noncanonical type.")
        if extent is None and opcode not in preamble:
            raise ValueError("Standard WMF drawing precedes its verified frame.")
        if extent is not None and origin is None and opcode not in preamble:
            origin=(0,0)
        if opcode == 0x26:
            if size < 5:
                raise ValueError("Standard WMF escape record is truncated.")
            escape,count=struct.unpack_from("<HH",data,pos+6)
            if escape != 15 or 10+count > size*2 or size*2-(10+count) > 1:
                raise ValueError("Standard WMF escape record is not a bounded comment.")
        if opcode in (0x0B,0x0C):
            if size != 5:
                raise ValueError("Standard WMF window record is invalid.")
            value=struct.unpack_from("<hh",data,pos+6)[::-1]
            if opcode == 0x0B:
                if origin is not None:
                    raise ValueError("Standard WMF window origin changes have no verified frame.")
                origin=value
            else:
                if extent is not None:
                    raise ValueError("Standard WMF window extent changes have no verified frame.")
                extent=value
        pos += size*2
        if opcode == 0:
            trailing_padding += len(data)-pos
            if trailing_padding > 1024*1024:
                raise ValueError("Standard WMF EOF padding exceeds its total byte budget.")
            if size != 3 or any(memoryview(data)[pos:]):
                raise ValueError("Standard WMF end record is invalid.")
            ended=True
            break
    if not ended or actual_max != max_record or extent is None or min(extent) <= 0:
        raise ValueError("Standard WMF has no verified positive logical frame.")
    origin=origin or (0,0)
    bbox=(*origin,origin[0]+extent[0],origin[1]+extent[1])
    if min(bbox) < -32768 or max(bbox) > 32767:
        raise ValueError("Standard WMF frame cannot be represented by a placeable wrapper.")
    head=struct.pack("<IHhhhhHI",0x9AC6CDD7,0,*bbox,1000,0)
    checksum=0
    for word in struct.unpack("<10H",head):
        checksum ^= word
    requested=tuple(max(1,round(value*1024/max(extent))) for value in extent)
    size=_fit_image_budget(requested,config)
    dpi=tuple((size[index]+0.25)*1000/extent[index] for index in (0,1))
    return head+struct.pack("<H",checksum)+data, size, dpi, dict(
        policy=WORD_STANDARD_WMF_POLICY,backend="pillow-wmf",logicalBounds=list(bbox),
        requestedLongEdge=1024,requestedWidth=requested[0],requestedHeight=requested[1],
        budgetLimited=size!=requested,width=size[0],height=size[1],
        ignoredTrailingZeroPaddingBytes=trailing_padding)


def static_image_failure(data, error):
    from PIL import Image
    source_format, stage = None, "identify"
    try:
        with Image.open(BytesIO(data)) as image:
            source_format = image.format
            stage = "decode"
    except Exception:
        if handling_memory_exhaustion():
            raise
    if data[:4] == b"\x01\x00\x00\x00" and data[40:44] == b" EMF":
        source_format = "EMF"
    elif data[:4] == b"\xd7\xcd\xc6\x9a":
        source_format = "WMF"
    elif data[:4] in (b"\x01\x00\x09\x00",b"\x02\x00\x09\x00"):
        source_format = "WMF"
    reason = "format-unrecognized-or-invalid" if stage == "identify" else "pixel-decode-failed"
    if source_format in {"WMF", "EMF"} and isinstance(error, OSError) and str(error) == "cannot find loader for this WMF file":
        reason = "metafile-renderer-unavailable"
    elif source_format == "WMF" and data[:4] in (b"\x01\x00\x09\x00",b"\x02\x00\x09\x00"):
        reason = "standard-wmf-frame-or-records-unverified"
    return dict(backend="pillow-static", sourceFormat=source_format, sourceBytes=len(data),
                sourceSha256=hashlib.sha256(data).hexdigest(), failureStage=stage,
                failureReason=reason, errorType=type(error).__name__)


def _image_budget(width, height, config):
    if (width <= 0 or height <= 0
            or width * height > config.get("maxImagePixels", 40000000)
            or max(width, height) > config.get("maxImageDimension", 8192)):
        raise DocumentError("DOCUMENT_TOO_LARGE", "Word static image pixel or dimension budget exceeded.")


def _fit_image_budget(requested, config):
    pixels = config.get("maxImagePixels", 40000000)
    dimension = config.get("maxImageDimension", 8192)
    if pixels < 1 or dimension < 1:
        raise DocumentError("DOCUMENT_TOO_LARGE", "Word static image pixel or dimension budget exceeded.")
    factor = min(1, dimension / max(requested), math.sqrt(pixels / (requested[0] * requested[1])))
    size = [max(1, int(value * factor)) for value in requested]
    if size[0] * size[1] > pixels:
        axis = 0 if size[0] >= size[1] else 1
        size[axis] = max(1, int(pixels // size[1 - axis]))
    _image_budget(*size, config)
    return tuple(size)


def _metafile_geometry(data, source_format):
    if len(data) < 44:
        raise ValueError("Metafile header is truncated.")
    if source_format == "EMF":
        left, top, right, bottom, frame_left, frame_top, frame_right, frame_bottom = struct.unpack_from("<8i", data, 8)
        spans = right - left, bottom - top
        frame = frame_right - frame_left, frame_bottom - frame_top
        if data[:4] != b"\x01\x00\x00\x00" or data[40:44] != b" EMF" or min(frame) <= 0:
            raise ValueError("EMF header has no verified positive physical frame.")
        units_per_inch = tuple(2540 * span / extent for span, extent in zip(spans, frame))
    else:
        left, top, right, bottom, units = struct.unpack_from("<4hH", data, 6)
        if data[:6] != b"\xd7\xcd\xc6\x9a\x00\x00" or data[22:26] != b"\x01\x00\x09\x00" or units == 0:
            raise ValueError("Invalid placeable WMF header.")
        spans = right - left, bottom - top
        units_per_inch = units, units
    if min(spans) <= 0:
        raise ValueError("Metafile has no positive native bounds.")
    return spans, units_per_inch


def _metafile_plan(data, source_format, config):
    spans, units_per_inch = _metafile_geometry(data, source_format)
    physical = tuple(span / units for span, units in zip(spans, units_per_inch))
    dpi = max(WORD_METAFILE_DPI, WORD_METAFILE_MIN_LONG_EDGE / max(physical))
    requested = [max(1, int(value * dpi)) for value in physical]
    long_axis = 0 if physical[0] >= physical[1] else 1
    requested[long_axis] = max(WORD_METAFILE_MIN_LONG_EDGE, requested[long_axis])
    requested = tuple(requested)
    size = _fit_image_budget(requested, config)
    render_dpi = tuple((pixels + 0.25) * units / span for pixels, units, span in zip(size, units_per_inch, spans))
    return size, render_dpi, physical, dict(
        policy=WORD_METAFILE_POLICY, backend="pillow-wmf", requestedDpi=WORD_METAFILE_DPI,
        minimumLongEdge=WORD_METAFILE_MIN_LONG_EDGE,
        requestedWidth=requested[0], requestedHeight=requested[1],
        budgetLimited=size != requested)


def materialize_static_image(data, config):
    from PIL import Image

    standard=_standard_wmf(data,config)
    pixels_data=standard[0] if standard else data
    with Image.open(BytesIO(pixels_data)) as image:
        source_format = "EMF" if image.format == "WMF" and data[:4] == b"\x01\x00\x00\x00" else image.format
        is_vector = source_format in {"WMF", "EMF"}
        source = dict(sourceFormat=source_format,
                      sourceMediaType={"WMF": "image/wmf", "EMF": "image/emf"}.get(source_format, Image.MIME.get(source_format)),
                      sourceBytes=len(data), sourceSha256=hashlib.sha256(data).hexdigest(),
                      isVector=is_vector, sourceWidth=image.width, sourceHeight=image.height,
                      sourceDimensionsBasis="metafile-native-raster" if is_vector else "decoded-pixels")
        if standard:
            frame=standard[3]['logicalBounds']
            source.update(sourceWidth=frame[2]-frame[0],sourceHeight=frame[3]-frame[1],
                          sourceDimensionsBasis="wmf-window-logical-units",sourceContainer="standard-wmf")
        source_dpi = image.info.get("dpi")
        if source_dpi is not None and not standard:
            try:
                values = source_dpi if isinstance(source_dpi, (tuple, list)) else [source_dpi]
                numeric = [float(value) for value in values]
                if numeric and all(math.isfinite(value) and value > 0 for value in numeric):
                    source["sourceDpi"] = numeric if isinstance(source_dpi, (tuple, list)) else numeric[0]
            except (TypeError, ValueError, OverflowError, ZeroDivisionError):
                pass
        if standard:
            _, expected, render_dpi, rasterization = standard
        elif is_vector:
            expected, render_dpi, physical, rasterization = _metafile_plan(data, source_format, config)
        else:
            _image_budget(*image.size, config)
        image.verify()
    with Image.open(BytesIO(pixels_data)) as image:
        if is_vector:
            image.load(dpi=render_dpi)
            if image.size != expected:
                raise ValueError("Metafile renderer returned dimensions different from the bounded plan.")
            if not standard:
                rasterization.update(width=image.width, height=image.height,
                                     dpiX=image.width / physical[0], dpiY=image.height / physical[1],
                                     physicalWidthInches=physical[0], physicalHeightInches=physical[1])
            source["rasterization"] = rasterization
        else:
            image.load()
        _image_budget(*image.size, config)
        width, height = image.size
        with image.convert("RGBA" if "A" in image.getbands() or "transparency" in image.info else "RGB") as pixels:
            buffer = BytesIO()
            pixels.save(buffer, format="PNG")
    output = buffer.getvalue()
    if len(output) > config.get("maxImageBytes", DEFAULT_MAX_IMAGE_BYTES):
        raise DocumentError("DOCUMENT_TOO_LARGE", "Word static image byte budget exceeded.")
    return dict(data=output, width=width, height=height, provenance=source)


def _name(tag):
    if tag.startswith("{"):
        namespace, local = tag[1:].split("}", 1)
        return namespace, local
    return "", tag


def _issue(graph, obj, code, message, known_loss=False, severity="warning", **details):
    ident = f"{obj['sourceId']}:issue:{code.lower()}"
    issues = graph.setdefault("issues", [])
    existing = next((issue for issue in issues if issue["id"] == ident), None)
    if existing is None:
        existing = dict(id=ident, sourceId=obj["sourceId"], code=code, severity=severity,
                        scope="object", message=message, knownLoss=known_loss,
                        source=deepcopy(obj.get("locator", {})),
                        fallback={"kind": "source-text" if obj["kind"] == "equation" else "layout-index",
                                  "route": obj.get("route"),
                                  "resources": ["reading.txt", "source.xml", "layout/index.txt"] if obj["kind"] == "equation" else ["layout/index.txt"]}, details=details)
        graph["issues"].append(existing)
    if ident not in obj.setdefault("issueIds", []):
        obj["issueIds"].append(ident)
    return ident


def _representation(graph, obj, role, text=None, **fields):
    ident = f"{obj['sourceId']}:representation:{role}"
    rep = dict(id=ident, ownerId=obj["sourceId"], sourceId=obj["sourceId"], role=role,
               kind="latex" if obj["kind"] == "equation" else "text", status="ready",
               origin="deterministic-transform", execution="ready", admission="accepted",
               sourceCoverage="accounted", correctness="not-independently-verified",
               visualMatch="not-verified", issueIds=list(obj.get("issueIds", [])))
    if text is not None:
        rep["text"] = text
    rep.update(fields)
    reps = graph.setdefault("representations", [])
    prior = next((index for index, value in enumerate(reps) if value["id"] == ident), None)
    if prior is None:
        reps.append(rep)
    else:
        reps[prior] = rep
    if ident not in obj.setdefault("representationIds", []):
        obj["representationIds"].append(ident)
    return rep


_MATH_PROPERTY_NODES = PROPS.keys() | set().union(*PROPS.values()) | {"mc", "mathPr"}
_W_CONTEXT = WORD_PROPS | {"vanish"}
MATH_TEXT_VERSION = "omml-recursive-text-v1"


def recursive_math_text(root):
    limitations = []

    def literal(text):
        return "".join(symbol_marker(ord(c)) if is_pua(c)
                       else f"[控制字符 U+{ord(c):04X}]" if ord(c) < 32 and c not in "\t\n\r"
                       else c for c in text or "")

    def children(node, name):
        return [c for c in node if _name(c.tag)[0] in M_NAMES and _name(c.tag)[1] == name]

    def prop(node, name, default=None):
        for properties in node:
            if _name(properties.tag)[1].endswith("Pr"):
                for value in properties:
                    if _name(value.tag)[0] in M_NAMES and _name(value.tag)[1] == name:
                        return next((v for k, v in value.attrib.items() if _name(k)[1] == "val"), "1")
        return default

    def render(node, depth=0):
        ns, tag = _name(node.tag)
        if depth > 128:
            limitations.append("OMML nesting exceeds recursive text budget")
            return "[OMML nesting limit: " + "".join(literal(n.text) for n in node.iter() if _name(n.tag)[1] == "t") + "]"
        def content(nodes):
            pieces = []
            for c in nodes:
                pieces.append(render(c, depth + 1))
                if (c.tail or "").strip():
                    limitations.append(f"{tag}: unexpected XML tail text")
                    pieces.append("[OMML XML text: " + literal(c.tail) + "]")
            return "".join(pieces)
        def slot(name, optional=False):
            found = children(node, name)
            if found:
                return content(found)
            if optional:
                return ""
            limitations.append(f"{tag}: missing {name}")
            return f"[OMML missing {name}]"
        if ns in M_NAMES:
            if tag == "t":
                return literal(node.text) + content(node)
            if tag in _MATH_PROPERTY_NODES:
                text = ""
                if (node.text or "").strip():
                    limitations.append(f"{tag}: unexpected property text")
                    text = "[OMML property text: " + literal(node.text) + "]"
                return text + content(node)
            if tag in {"oMath", "oMathPara", "r", "e", "num", "den", "sub", "sup", "deg", "lim", "fName", "mr"}:
                text = ""
                if (node.text or "").strip():
                    limitations.append(f"{tag}: unexpected XML text")
                    text = "[OMML XML text: " + literal(node.text) + "]"
                return text + content(node)
            required = {"f": {"num", "den"}, "sSub": {"e", "sub"}, "sSup": {"e", "sup"},
                        "sSubSup": {"e", "sub", "sup"}, "sPre": {"e", "sub", "sup"},
                        "rad": {"e", "deg"}, "func": {"fName", "e"},
                        "limLow": {"e", "lim"}, "limUpp": {"e", "lim"},
                        "nary": {"e", "sub", "sup"}, "d": {"e"}, "m": {"mr"},
                        "eqArr": {"e"}, "acc": {"e"}, "bar": {"e"}, "groupChr": {"e"},
                        "box": {"e"}, "borderBox": {"e"}, "phantom": {"e"}}.get(tag)
            if required is not None:
                extra = content(c for c in node if _name(c.tag)[0] not in M_NAMES or _name(c.tag)[1] not in required)
                if (node.text or "").strip():
                    limitations.append(f"{tag}: unexpected XML text")
                    extra += "[OMML XML text: " + literal(node.text) + "]"
                if tag == "f":
                    value = f"({slot('num')})/({slot('den')})"
                    if prop(node, "type", "bar") == "noBar":
                        value = f"stack({slot('num')}; {slot('den')})"
                elif tag in {"sSub", "sSup", "sSubSup", "sPre"}:
                    indices = ("_{" + slot("sub") + "}" if "sub" in required else "") + ("^{" + slot("sup") + "}" if "sup" in required else "")
                    value = indices + "(" + slot("e") + ")" if tag == "sPre" else "(" + slot("e") + ")" + indices
                elif tag == "rad":
                    degree = "" if prop(node, "degHide") in {"1", "true", "on"} else slot("deg", True)
                    value = f"root[{degree}]({slot('e')})" if degree else f"sqrt({slot('e')})"
                elif tag == "func":
                    value = slot("fName") + "(" + slot("e") + ")"
                elif tag in {"limLow", "limUpp"}:
                    value = "(" + slot("e") + ")" + ("_{" if tag == "limLow" else "^{") + slot("lim") + "}"
                elif tag == "nary":
                    op = literal(prop(node, "chr", "∫"))
                    sub = "" if prop(node, "subHide") in {"1", "true", "on"} else slot("sub", True)
                    sup = "" if prop(node, "supHide") in {"1", "true", "on"} else slot("sup", True)
                    value = op + ("_{" + sub + "}" if sub else "") + ("^{" + sup + "}" if sup else "") + "(" + slot("e") + ")"
                elif tag == "d":
                    values = children(node, "e")
                    inner = literal(prop(node, "sepChr", "|")).join(content([c]) for c in values) if values else slot("e")
                    value = literal(prop(node, "begChr", "(")) + inner + literal(prop(node, "endChr", ")"))
                elif tag == "m":
                    rows = children(node, "mr")
                    rendered_rows = []
                    for row in rows:
                        cells = children(row, "e")
                        rendered = ", ".join(content([e]) for e in cells)
                        if not cells:
                            limitations.append("mr: missing e")
                            rendered = "[OMML missing e]"
                        if (row.text or "").strip():
                            limitations.append("mr: unexpected XML text")
                            rendered = "[OMML XML text: " + literal(row.text) + "]" + rendered
                        rendered += content(c for c in row if _name(c.tag)[0] not in M_NAMES or _name(c.tag)[1] != "e")
                        if (row.tail or "").strip():
                            limitations.append("mr: unexpected XML tail text")
                            rendered += "[OMML XML text: " + literal(row.tail) + "]"
                        rendered_rows.append(rendered)
                    value = "matrix[" + ("; ".join(rendered_rows) if rows else slot("mr")) + "]"
                elif tag == "eqArr":
                    values = children(node, "e")
                    value = "array[" + ("; ".join(content([c]) for c in values) if values else slot("e")) + "]"
                else:
                    details = f"[{literal(prop(node, 'chr'))}]" if prop(node, "chr") else ""
                    value = tag + details + "(" + slot("e") + ")"
                return value + extra
        elif ns in W_NAMES and tag in _W_CONTEXT:
            return content(node)
        label = f"{{{ns}}}{tag}" if ns not in M_NAMES else tag
        limitations.append(f"uninterpreted structure {label}")
        attrs = " ".join(f"{_name(k)[1]}={literal(v)}" for k, v in node.attrib.items())
        return f"[OMML {label}" + (" " + attrs if attrs else "") + ": " + literal(node.text) + content(node) + "]"

    text = render(root)
    if not text.strip():
        text = "[OMML empty equation]"
        limitations.append("Source equation has no visible content")
    return {"text": text, "limitations": sorted(set(limitations)),
            "provenance": {"backend": "omml-recursive-text", "version": MATH_TEXT_VERSION,
                           "scope": "single source OMML; linear structural approximation",
                           "limitations": sorted(set(limitations)),
                           "typographyAndPlacement": "not-reconstructed"}}


def word_math_health():
    return {"backend": "omml-latex", "version": OMML_LATEX_VERSION, "state": "ready",
            "symbolMapVersion": SYMBOL_MAP_VERSION, "symbolMapSha256": SYMBOL_MAP_SHA256,
            "correctness": "not-independently-verified",
            "textFallback": {"backend": "omml-recursive-text", "version": MATH_TEXT_VERSION, "state": "ready"}}


def _materialize_math(graph, obj):
    attrs = obj["attributes"]
    try:
        root = parse_omml(obj.get("sourceXml", ""))
    except (LookupError, ValueError, ET.ParseError, DefusedXmlException) as error:
        if handling_memory_exhaustion():
            raise
        _issue(graph, obj, "MATH_SOURCE_INVALID", "Source OMML cannot be parsed safely.", error=str(error)[:500])
        attrs["disposition"] = "unresolved"
        return _representation(graph, obj, "reading", execution="blocked", status="blocked",
                               admission="rejected", sourceCoverage="unknown")

    reason = None
    try:
        result = render_omml(root)
    except (OSError, ValueError, TypeError) as error:
        if handling_memory_exhaustion():
            raise
        reason = "MATH_CONVERSION_FAILED"
        _issue(graph, obj, reason, str(error)[:500])
    else:
        if result["provenance"].get("symbolMappings"):
            _issue(graph, obj, "SYMBOL_PUA_DECODED", "OMML symbols decoded using declared source fonts and locked tables.",
                   severity="info", mappings=result["provenance"]["symbolMappings"])
        diagnostics = {}
        for diagnostic in result["diagnostics"]:
            diagnostics.setdefault(diagnostic["code"], []).append(diagnostic)
        for code, entries in diagnostics.items():
            _issue(graph, obj, code, "OMML LaTeX reading contains explicit source limitations.", diagnostics=entries)
        attrs["mathProfile"] = {"version": OMML_LATEX_VERSION, "diagnostics": result["diagnostics"],
                                "layoutNotes": result["provenance"]["layoutNotes"]}
        if attrs.get("knownError"):
            reason = "MATH_KNOWN_ERROR"
            _issue(graph, obj, reason, "Source equation is marked with a known mathematical error.", known_loss=True)
            _representation(graph, obj, "candidate", result["text"], admission="rejected",
                            correctness="known-error", sourceCoverage=result["sourceCoverage"],
                            provenance=result["provenance"])

    source_text = recursive_math_text(root)
    _representation(graph, obj, "source-text", source_text["text"], kind="text",
                    sourceCoverage="partial" if source_text["limitations"] else "accounted",
                    provenance=source_text["provenance"])
    if reason is not None:
        attrs["disposition"] = "unresolved"
        return _representation(graph, obj, "reading", source_text["text"], kind="text",
                               sourceCoverage="partial", provenance={**source_text["provenance"], "reason": reason})
    attrs["disposition"] = "unresolved" if result["diagnostics"] else "represented"
    return _representation(graph, obj, "reading", result["text"],
                           sourceCoverage=result["sourceCoverage"], provenance=result["provenance"],
                           diagnostics=result["diagnostics"])
