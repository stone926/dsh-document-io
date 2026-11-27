from collections.abc import Sequence
from math import isfinite
import re
import zipfile
from lxml import etree
import copy
import posixpath
from .pptx_charts import C
from .pptx_diagrams import DGM
from .pptx_geometry import group_transform
from .symbol_maps import project_symbol_text, canonical_symbol_font, is_pua
from .exhaustion import handling_memory_exhaustion

MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
A14 = "{http://schemas.microsoft.com/office/drawing/2010/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
OFFICE_RELATIONSHIPS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
SUPPORTED_CHOICE_NAMESPACES = frozenset(namespace[1:-1] for namespace in (MC, A, A14, C, DGM, M, P, OFFICE_RELATIONSHIPS))
EQUATION_OBJECT_MARKER = "[equation object not decoded]"
EQUATION_OBJECT_CODE = "MATH_OBJECT_NOT_DECODED"
EQUATION_PROGRAM_PREFIX = "equation."
EMBEDDED_OBJECT_MARKER = "[embedded object not shown]"
OBJECT_MARKER_URI = "urn:dsh-document-io:generated-object-marker"
GROUP_PROPERTY_TAGS = (P + "nvGrpSpPr", P + "grpSpPr", P + "extLst")
SLIDE = re.compile(r"ppt/(?:slides/slide|notesSlides/notesSlide)\d+\.xml")


def _declared_font(node, symbol=True):
    parent = node.getparent()
    latin_fallback = None
    while parent is not None:
        properties = [c for c in parent if c.tag in (A + "rPr", A + "defRPr",
            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr")]
        for props in properties:
            sym = props.find(A + "sym")
            if symbol and sym is not None:
                return sym.get("typeface")
            fonts = props.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts")
            if fonts is not None:
                values = {v for k, v in fonts.attrib.items() if k.rsplit("}", 1)[-1] in ("ascii", "hAnsi")}
                if len(values) == 1:
                    return values.pop()
            latin = props.find(A + "latin")
            if latin is not None:
                if not symbol:
                    return latin.get("typeface")
                if latin_fallback is None:
                    latin_fallback = latin.get("typeface")
        if parent.tag == A + "p":
            defaults = parent.find(A + "pPr/" + A + "defRPr")
            if defaults is not None:
                sym = defaults.find(A + "sym")
                latin = defaults.find(A + "latin")
                if symbol and sym is not None:
                    return sym.get("typeface")
                if latin is not None:
                    if not symbol:
                        return latin.get("typeface")
                    if latin_fallback is None:
                        latin_fallback = latin.get("typeface")
            break
        parent = parent.getparent()
    return latin_fallback


def _project_symbols(root, part, audit, slide_number=None):
    changed = 0
    for index, node in enumerate(n for n in root.iter() if n.tag in (A + "t", M + "t")):
        value = node.text or ""
        symbol_font, latin_font = _declared_font(node), _declared_font(node, symbol=False)
        pieces, mappings, unmapped = [], [], []
        for scalar, char in enumerate(value):
            font = symbol_font if is_pua(char) else latin_font
            projected, mapped, unknown = project_symbol_text(char, font,
                decode_bytes=bool(canonical_symbol_font(latin_font)))
            pieces.append(projected)
            mappings.extend(dict(entry, scalarIndex=scalar) for entry in mapped)
            unmapped.extend(dict(entry, scalarIndex=scalar) for entry in unknown)
        text = "".join(pieces)
        if text == value:
            continue
        node.text = text
        changed += 1
        context = dict(format="pptx", part=part, sourceId=f"{part}:text:{index}")
        if slide_number is not None:
            context["slide"] = slide_number
        for key, records, code in (("mappings", mappings, "SYMBOL_PUA_DECODED"),
                                   ("unmapped", unmapped, "SYMBOL_PUA_UNMAPPED")):
            audit.setdefault(key, []).extend(dict(context, **entry) for entry in records)
            if records:
                prior = next((entry for entry in audit.setdefault("alerts", [])
                    if entry["code"] == code and entry.get("part") == part), None)
                if prior is None:
                    prior = dict(context, code=code, sourceIds=[], codePoints=[], characterCount=0,
                        severity="warning" if key == "unmapped" else "info",
                        message="Declared-font symbols decoded with locked mapping evidence." if key == "mappings"
                            else "Symbols have no verified font mapping; visible codepoint markers retain their source positions.")
                    audit["alerts"].append(prior)
                prior["sourceIds"].append(context["sourceId"])
                prior["codePoints"] = sorted(set(prior["codePoints"]) | {entry["sourceCodepoint"] for entry in records})
                prior["characterCount"] += len(records)
    return changed


def _part_slides(archive):
    result = {}
    relationships = "{http://schemas.openxmlformats.org/package/2006/relationships}"
    office_relationships = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    try:
        presentation = etree.fromstring(archive.read("ppt/presentation.xml"), _parser())
        rels = etree.fromstring(archive.read("ppt/_rels/presentation.xml.rels"), _parser())
        targets = {node.get("Id"): node.get("Target", "") for node in rels.iter(relationships + "Relationship")
            if node.get("Type", "").endswith("/slide") and node.get("TargetMode") != "External"}
        sequence = presentation.find(P + "sldIdLst")
        for ordinal, node in enumerate(sequence if sequence is not None else [], 1):
            target = targets.get(node.get(office_relationships + "id"))
            if target:
                part = posixpath.normpath(posixpath.join("ppt", target)) if not target.startswith("/") else target.lstrip("/")
                result[part] = ordinal
    except (KeyError, etree.XMLSyntaxError):
        if handling_memory_exhaustion():
            raise
    for name in archive.namelist():
        notes = re.fullmatch(r"ppt/notesSlides/_rels/(notesSlide\d+\.xml)\.rels", name)
        if notes:
            try:
                root = etree.fromstring(archive.read(name), _parser())
                targets = [node.get("Target", "") for node in root.iter(relationships + "Relationship")
                    if node.get("Type", "").endswith("/slide") and node.get("TargetMode") != "External"]
                if len(targets) == 1:
                    part = (posixpath.normpath(posixpath.join("ppt/notesSlides", targets[0]))
                            if not targets[0].startswith("/") else targets[0].lstrip("/"))
                    if part in result:
                        result["ppt/notesSlides/" + notes.group(1)] = result[part]
            except etree.XMLSyntaxError:
                if handling_memory_exhaustion():
                    raise
    return result


def _empty_math_source(math):
    harmless = {A14 + "m", *(M + name for name in ("oMath", "oMathPara", "oMathParaPr", "r", "rPr", "t", "sty", "scr", "nor", "lit", "aln", "brk"))}
    return all(node.tag in harmless and not (node.text or "").strip() for node in math.iter())


def _image_fill_pictures(branch):
    converted = 0
    for shape in list(branch.iter(P + "sp")):
        props = shape.find(P + "spPr")
        fill = props.find(A + "blipFill") if props is not None else None
        if fill is None or fill.find(A + "blip") is None or any((n.text or "").strip() for n in shape.iter(A + "t")):
            continue
        source_nv = shape.find(P + "nvSpPr")
        parent = shape.getparent()
        if source_nv is None or parent is None:
            continue
        picture = etree.Element(P + "pic")
        nonvisual = etree.SubElement(picture, P + "nvPicPr")
        for tag in ("cNvPr", "cNvPicPr", "nvPr"):
            original = source_nv.find(P + tag)
            nonvisual.append(copy.deepcopy(original) if original is not None else etree.Element(P + tag))
        image = copy.deepcopy(fill)
        image.tag = P + "blipFill"
        picture.append(image)
        geometry = copy.deepcopy(props)
        geometry.remove(geometry.find(A + "blipFill"))
        picture.append(geometry)
        parent.replace(shape, picture)
        converted += 1
    return converted


def _fallback_images_available(branch, part, archive):
    from io import BytesIO
    from PIL import Image
    office = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    package = "{http://schemas.openxmlformats.org/package/2006/relationships}"
    rel_part = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    try:
        rels = etree.fromstring(archive.read(rel_part), _parser())
        targets = {node.get("Id"): node.get("Target", "") for node in rels.iter(package + "Relationship")
            if node.get("Type", "").endswith("/image") and node.get("TargetMode") != "External"}
        images = list(branch.iter(A + "blip"))
        if not images:
            return False
        for image in images:
            target = targets.get(image.get(office + "embed"))
            if not target:
                return False
            target = (posixpath.normpath(posixpath.join(posixpath.dirname(part), target))
                      if not target.startswith("/") else target.lstrip("/"))
            if not 0 < archive.getinfo(target).file_size <= 16 * 1024**2:
                return False
            with Image.open(BytesIO(archive.read(target))) as decoded:
                if decoded.width * decoded.height > 40_000_000 or max(decoded.size) > 8192:
                    return False
                decoded.verify()
        return True
    except (KeyError, etree.XMLSyntaxError, OSError, ValueError, zipfile.BadZipFile, Image.DecompressionBombError):
        if handling_memory_exhaustion():
            raise
        return False


def _parser():
    return etree.XMLParser(resolve_entities=False, no_network=True, remove_comments=False)


def _ole_preview_picture(data):
    for picture in data.iter(P + "pic"):
        blip = picture.find(P + "blipFill/" + A + "blip")
        identity = picture.find(P + "nvPicPr/" + P + "cNvPr")
        if blip is not None and blip.get(OFFICE_RELATIONSHIPS + "embed") and identity is not None:
            return picture
    return None


def _copy_frame_identity(frame, identity):
    source = frame.find(P + "nvGraphicFramePr/" + P + "cNvPr")
    identity.set("id", source.get("id", "0") if source is not None else "0")
    identity.set("name", source.get("name", "") if source is not None else "")


def _mapped_transform(
    source: etree._Element | None, groups: Sequence[etree._Element] = ()
) -> etree._Element | None:
    from pptx.oxml.simpletypes import ST_Coordinate

    if source is None:
        return None
    transform = copy.deepcopy(source)
    offset, extent = transform.find(A + "off"), transform.find(A + "ext")
    if offset is None or extent is None:
        return None
    try:
        left = ST_Coordinate.from_xml(offset.attrib["x"])
        top = ST_Coordinate.from_xml(offset.attrib["y"])
        width, height = int(extent.attrib["cx"]), int(extent.attrib["cy"])
        if width < 0 or height < 0:
            return None
        for group in groups:
            mapping = group_transform(group)
            if mapping is None:
                return None
            scale_x, scale_y, shift_x, shift_y = mapping
            left, top = shift_x + scale_x * left, shift_y + scale_y * top
            width, height = scale_x * width, scale_y * height
        if not all(isfinite(value) for value in (left, top, width, height)):
            return None
        if groups:
            offset.set("x", str(round(left)))
            offset.set("y", str(round(top)))
            extent.set("cx", str(round(width)))
            extent.set("cy", str(round(height)))
    except (KeyError, TypeError, ValueError, OverflowError):
        return None
    transform.tag = A + "xfrm"
    transform.tail = None
    return transform


def _frame_transform(frame, groups=()):
    return _mapped_transform(frame.find(P + "xfrm"), groups)


def _enclosing_groups(node, container):
    groups = []
    ancestor = node.getparent()
    while ancestor is not None and ancestor is not container:
        if ancestor.tag == P + "grpSp":
            groups.append(ancestor)
        ancestor = ancestor.getparent()
    return groups


def _set_transform(picture, transform):
    properties = picture.find(P + "spPr")
    if properties is None:
        properties = etree.SubElement(picture, P + "spPr")
    existing = properties.find(A + "xfrm")
    if existing is not None:
        properties.remove(existing)
    properties.insert(0, transform)


def _picture_shape(frame, preview, container, groups=()):
    picture = copy.deepcopy(preview)
    _copy_frame_identity(frame, picture.find(P + "nvPicPr/" + P + "cNvPr"))
    transform = _frame_transform(frame, groups)
    if transform is None:
        holders = _enclosing_groups(preview, container)
        if holders:
            transform = _mapped_transform(picture.find(P + "spPr/" + A + "xfrm"), holders)
    if transform is not None:
        _set_transform(picture, transform)
    return picture


def _marker_shape(frame, text):
    shape = etree.Element(P + "sp")
    nonvisual = etree.SubElement(shape, P + "nvSpPr")
    _copy_frame_identity(frame, etree.SubElement(nonvisual, P + "cNvPr"))
    etree.SubElement(nonvisual, P + "cNvSpPr", txBox="1")
    extensions = etree.SubElement(etree.SubElement(nonvisual, P + "nvPr"), P + "extLst")
    etree.SubElement(extensions, P + "ext", uri=OBJECT_MARKER_URI)
    properties = etree.SubElement(shape, P + "spPr")
    transform = _frame_transform(frame)
    if transform is not None:
        properties.append(transform)
    geometry = etree.SubElement(properties, A + "prstGeom", prst="rect")
    etree.SubElement(geometry, A + "avLst")
    body = etree.SubElement(shape, P + "txBody")
    etree.SubElement(body, A + "bodyPr")
    etree.SubElement(body, A + "lstStyle")
    paragraph = etree.SubElement(body, A + "p")
    etree.SubElement(etree.SubElement(paragraph, A + "pPr"), A + "buNone")
    etree.SubElement(etree.SubElement(paragraph, A + "r"), A + "t").text = text
    return shape


def _is_object_marker(shape):
    extensions = shape.find(P + "nvSpPr/" + P + "nvPr/" + P + "extLst")
    if extensions is None:
        return False
    return any(extension.get("uri") == OBJECT_MARKER_URI for extension in extensions.iter(P + "ext"))


def _replace_element(element, shape):
    shape.tail = element.tail
    element.getparent().replace(element, shape)


def _element_children(node):
    return [child for child in node if isinstance(child.tag, str)]


def _prune_alternate_choices(root):
    for alternate in list(root.iter(MC + "AlternateContent")):
        selected = False
        for choice in list(alternate.iterchildren(MC + "Choice")):
            required = choice.get("Requires", "").split()
            namespaces = choice.nsmap
            if not selected and required and all(namespaces.get(prefix) in SUPPORTED_CHOICE_NAMESPACES for prefix in required):
                selected = True
            else:
                alternate.remove(choice)


def _has_readable_visual_shape(branch):
    for shape in branch.iter(P + "graphicFrame", P + "pic"):
        if shape.tag == P + "graphicFrame":
            if next(shape.iter(P + "oleObj"), None) is None:
                return True
        elif not any(parent.tag == P + "graphicFrame" for parent in shape.iterancestors()):
            return True
    return False


def _sole_content_groups(frame):
    node, groups = frame, []
    parent = node.getparent()
    while parent is not None and parent.tag == P + "grpSp":
        content = [child for child in _element_children(parent) if child.tag not in GROUP_PROPERTY_TAGS]
        if content != [node]:
            break
        groups.append(parent)
        node, parent = parent, parent.getparent()
    return node, groups


def _wrapping_fallback(frame):
    outermost, groups = _sole_content_groups(frame)
    choice = outermost.getparent()
    alternate = choice.getparent() if choice is not None else None
    if alternate is None or alternate.tag != MC + "AlternateContent" or alternate.getparent() is None:
        return None, None, groups
    if alternate.find(MC + "Choice") is not choice:
        return None, None, groups
    if _element_children(choice) != [outermost]:
        return None, None, groups
    return alternate, alternate.find(MC + "Fallback"), groups


def _attached(node, root):
    while node is not None:
        if node is root:
            return True
        node = node.getparent()
    return False


def _in_alternate_branch(frame):
    ancestor = frame.getparent()
    while ancestor is not None:
        if ancestor.tag in (MC + "Choice", MC + "Fallback"):
            return True
        ancestor = ancestor.getparent()
    return False


def _ole_picture_replacement(frame, data, part, archive):
    preview = _ole_preview_picture(data)
    if preview is not None and _fallback_images_available(preview, part, archive):
        return _picture_shape(frame, preview, data), "preview-picture", frame
    alternate, fallback, groups = _wrapping_fallback(frame)
    if fallback is None or "".join(fallback.itertext()).strip():
        return None
    picture = _ole_preview_picture(fallback)
    if picture is not None and _fallback_images_available(picture, part, archive):
        return _picture_shape(frame, picture, fallback, groups), "fallback-picture", alternate
    return None


def _ole_marker(program, wrapped):
    if program.lower().startswith(EQUATION_PROGRAM_PREFIX):
        return EQUATION_OBJECT_MARKER, "text-marker"
    if wrapped:
        return EMBEDDED_OBJECT_MARKER, "not-shown-marker"
    return None


def _record_equation_marker(audit, part, source_id, slide_number):
    alerts = audit.setdefault("alerts", [])
    prior = next((entry for entry in alerts
                  if entry["code"] == EQUATION_OBJECT_CODE and entry.get("part") == part), None)
    if prior is None:
        prior = dict(code=EQUATION_OBJECT_CODE, severity="warning", format="pptx", part=part,
                     origin="generated-diagnostic", sourceIds=[], objectCount=0,
                     message="Embedded equation objects have no decoded text and no usable preview picture; "
                             "visible markers retain their positions.")
        if slide_number is not None:
            prior["slide"] = slide_number
        alerts.append(prior)
    prior["sourceIds"].append(source_id)
    prior["objectCount"] += 1


def _ole_frames(root):
    frames = []
    for frame in root.iter(P + "graphicFrame"):
        data = frame.find(A + "graphic/" + A + "graphicData")
        objects = list(data.iter(P + "oleObj")) if data is not None else []
        if objects:
            frames.append((len(frames), frame, data, objects))
    return frames


class _OleObject:

    def __init__(self, ordinal, frame, data, program):
        self.ordinal = ordinal
        self.frame = frame
        self.data = data
        self.program = program
        self.wrapped = _in_alternate_branch(frame)
        self.shape = None
        self.disposition = None

    def replace(self, target, shape, disposition):
        removed = sum(1 for _ in target.iter(MC + "AlternateContent"))
        _replace_element(target, shape)
        self.shape = shape
        self.disposition = disposition
        return removed


def _textless_ole_objects(frames, root):
    found = []
    for ordinal, frame, data, _ in frames:
        if not _attached(frame, root) or "".join(frame.itertext()).strip():
            continue
        objects = list(data.iter(P + "oleObj"))
        if not objects:
            continue
        program = next((node.get("progId") for node in objects if node.get("progId")), "")
        found.append(_OleObject(ordinal, frame, data, program))
    return found


def _replace_ole_pictures(objects, root, part, archive):
    branches = 0
    for entry in objects:
        if not _attached(entry.frame, root):
            continue
        replacement = _ole_picture_replacement(entry.frame, entry.data, part, archive)
        if replacement is not None:
            shape, disposition, target = replacement
            branches += entry.replace(target, shape, disposition)
    return branches


def _mark_ole_objects(objects, root):
    branches = 0
    for entry in objects:
        if entry.shape is not None or not _attached(entry.frame, root):
            continue
        marker = _ole_marker(entry.program, entry.wrapped)
        if marker is not None:
            text, disposition = marker
            branches += entry.replace(entry.frame, _marker_shape(entry.frame, text), disposition)
    return branches


def _record_ole_objects(objects, root, part, audit, slide_number=None):
    replaced = 0
    for entry in objects:
        if entry.shape is None:
            continue
        replaced += 1
        if not _attached(entry.shape, root):
            continue
        source_id = f"{part}:oleObject:{entry.ordinal}"
        record = dict(part=part, sourceId=source_id, progId=entry.program, disposition=entry.disposition)
        if slide_number is not None:
            record["slide"] = slide_number
        audit.setdefault("oleObjects", []).append(record)
        if entry.disposition == "text-marker":
            _record_equation_marker(audit, part, source_id, slide_number)
    return replaced


def _math_latex(math):
    node = None
    for tag in (M + "oMath", M + "oMathPara"):
        node = math.find(tag)
        if node is not None:
            break
    if node is None:
        return None, False
    clean = copy.deepcopy(node)
    for parent in list(clean.iter()):
        for child in list(parent):
            if isinstance(child.tag, str) and not child.tag.startswith("{" + M[1:-1] + "}"):
                parent.remove(child)
    try:
        from .omml_latex import convert_omml
        converted = convert_omml(etree.tostring(clean, encoding="unicode"))
        text = re.sub(r"^(?:\\ |\s)+|(?:\\ |\s)+\Z", "", converted.get("text") or "")
        if not text:
            return None, False
        return "$" + text + "$", not converted.get("diagnostics")
    except (ValueError, etree.LxmlError):
        if handling_memory_exhaustion():
            raise
        return None, False


def flatten_alternate_content(source, target, audit=None, *, slide_limit=None, slide_numbers=None, max_xml_bytes=None):
    from .pptx_package import check_xml_bytes

    changed = 0
    math_changed = 0
    math_partial = 0
    symbol_changed = 0
    object_changed = 0
    audit = {} if audit is None else audit
    with zipfile.ZipFile(source) as archive, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as output:
        slides = _part_slides(archive) if slide_numbers is None else slide_numbers
        for info in archive.infolist():
            slide_number = slides.get(info.filename)
            needs_normalization = slide_number is not None or (slide_numbers is None and SLIDE.fullmatch(info.filename))
            if slides and slide_limit is not None:
                needs_normalization = slide_number is not None and slide_number <= slide_limit
            data = archive.read(info.filename)
            if needs_normalization:
                prior_changes = changed + math_changed
                try:
                    root = etree.fromstring(data, _parser())
                except etree.XMLSyntaxError:
                    if handling_memory_exhaustion():
                        raise
                    output.writestr(copy.copy(info), data)
                    continue
                ole_frames = _ole_frames(root)
                _prune_alternate_choices(root)
                ole_objects = _textless_ole_objects(ole_frames, root)
                changed += _replace_ole_pictures(ole_objects, root, info.filename, archive)
                for alternate in list(root.iter(MC + "AlternateContent")):
                    if not _attached(alternate, root):
                        continue
                    branch = alternate.find(MC + "Choice")
                    fallback = alternate.find(MC + "Fallback")
                    empty_math = list(branch.iter(A14 + "m")) if branch is not None else []
                    has_visual_shape = branch is not None and _has_readable_visual_shape(branch)
                    if (empty_math and all(_empty_math_source(node) for node in empty_math)
                            and not has_visual_shape and not "".join(branch.itertext()).strip() and fallback is not None
                            and any(True for _ in fallback.iter(A + "blipFill"))):
                        image_count = _image_fill_pictures(fallback) if _fallback_images_available(fallback, info.filename, archive) else 0
                        if image_count:
                            branch = fallback
                            math_changed += len(empty_math)
                            alert = dict(code="MATH_SOURCE_EMPTY", severity="warning", format="pptx",
                                part=info.filename, sourceId=f"{info.filename}:alternate:{changed}",
                                fallback="embedded-image", imageCount=image_count,
                                message="Office Math source is empty; its existing image fallback is retained for visual reading.")
                            if info.filename in slides:
                                alert["slide"] = slides[info.filename]
                            audit.setdefault("alerts", []).append(alert)
                        else:
                            for node in empty_math:
                                parent = node.getparent()
                                if parent is not None and parent.tag == A + "p":
                                    run = etree.Element(A + "r")
                                    etree.SubElement(run, A + "t").text = "[equation unavailable: source empty]"
                                    parent.replace(node, run)
                                    math_changed += 1
                            alert = dict(code="MATH_SOURCE_EMPTY", severity="warning", format="pptx",
                                part=info.filename, sourceId=f"{info.filename}:alternate:{changed}",
                                fallback="image-part-empty-or-unavailable", origin="generated-diagnostic",
                                message="Office Math source and its image fallback are empty or unavailable; a visible equation marker retains the source position.")
                            if info.filename in slides:
                                alert["slide"] = slides[info.filename]
                            audit.setdefault("alerts", []).append(alert)
                    if branch is None or (fallback is not None and not has_visual_shape
                            and not "".join(branch.itertext()).strip() and "".join(fallback.itertext()).strip()):
                        branch = fallback
                    parent = alternate.getparent()
                    if parent is None:
                        continue
                    index = parent.index(alternate)
                    if branch is not None:
                        for child in list(branch):
                            parent.insert(index, child)
                            index += 1
                    parent.remove(alternate)
                    changed += 1
                changed += _mark_ole_objects(ole_objects, root)
                part_objects = _record_ole_objects(ole_objects, root, info.filename, audit, slide_number)
                object_changed += part_objects
                part_symbols = _project_symbols(root, info.filename, audit, slides.get(info.filename))
                symbol_changed += part_symbols
                for math_index, math in enumerate(list(root.iter(A14 + "m"))):
                    if _empty_math_source(math):
                        parent = math.getparent()
                        if parent is not None:
                            run = etree.Element(A + "r")
                            etree.SubElement(run, A + "t").text = "[equation unavailable: source empty]"
                            parent.replace(math, run)
                            math_changed += 1
                            audit.setdefault("alerts", []).append(dict(code="MATH_SOURCE_EMPTY", severity="warning",
                                format="pptx", part=info.filename, sourceId=f"{info.filename}:math:{math_index}",
                                origin="generated-diagnostic", reason="source-has-no-equation-content",
                                message="Office Math source contains no equation content; a visible equation marker retains the source position."))
                            if info.filename in slides:
                                audit["alerts"][-1]["slide"] = slides[info.filename]
                        continue
                    text, complete = _math_latex(math)
                    if text is None:
                        text = "".join(node.text or "" for node in math.iter(M + "t"))
                        complete = False
                    if not complete or r"\text{[OMML" in text:
                        math_partial += 1
                        alert = dict(code="MATH_SOURCE_UNRESOLVED", severity="warning", format="pptx",
                                     part=info.filename, sourceId=f"{info.filename}:math:{math_index}",
                                     message="Office Math source could only be partially represented in the reading.")
                        if slide_number is not None:
                            alert["slide"] = slide_number
                        audit.setdefault("alerts", []).append(alert)
                        if not text.strip():
                            text = "[equation unavailable: source unresolved]"
                    parent = math.getparent()
                    if not text or parent is None or parent.tag != A + "p":
                        continue
                    index = parent.index(math)
                    previous_text = "".join(parent[index - 1].itertext()) if index > 0 else ""
                    run = etree.Element(A + "r")
                    rpr = next((node for node in math.iter(A + "rPr")), None)
                    if rpr is not None:
                        run.append(copy.deepcopy(rpr))
                    text_node = etree.SubElement(run, A + "t")
                    text_node.text = (" " if previous_text and not previous_text.endswith((" ", "\n")) else "") + text
                    parent.insert(index, run)
                    parent.remove(math)
                    math_changed += 1
                if changed + math_changed != prior_changes or part_symbols or part_objects:
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                    if max_xml_bytes is not None:
                        check_xml_bytes(len(data), max_xml_bytes)
            output.writestr(copy.copy(info), data)
    if not changed and not math_changed and not symbol_changed and not object_changed:
        target.seek(0)
        target.truncate()
        return source, 0, 0, 0
    return target, changed, math_changed, math_partial
