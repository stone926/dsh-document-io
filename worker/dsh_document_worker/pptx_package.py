from copy import copy
import posixpath
from shutil import copyfileobj
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree

from .errors import DocumentError
from .validation import OFFICE_INPUT_LIMITS
from .opc_paths import resolve_target

CONTENT_TYPES = "[Content_Types].xml"
RELATIONSHIP = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
XML_SUFFIXES = (".xml", ".rels", ".svg", ".vml")
XML_RELATIONSHIPS = {"authors", "commentAuthors", "comments", "diagramData"}
SLIDE_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"


def _rel_part(owner):
    return posixpath.join(posixpath.dirname(owner), "_rels", posixpath.basename(owner) + ".rels")


def _rel_kind(node):
    return node.get("Type", "").rsplit("/", 1)[-1]


def _slide_rid(node):
    return next(value for key, value in node.attrib.items() if key.endswith("}id"))


def _local(node):
    return node.tag.rsplit("}", 1)[-1] if isinstance(node.tag, str) else ""


def check_xml_bytes(size, limit):
    if size > limit:
        raise DocumentError("DOCUMENT_TOO_LARGE", "Presentation package exceeds its XML byte budget.")


class PresentationParts:
    def __init__(self, archive, config, slide_limit):
        self.archive = archive
        self.xml_limit = config.get("maxXmlBytes", OFFICE_INPUT_LIMITS["maxXmlBytes"])
        self.package_relationships = self._xml(_rel_part(""))
        main = next(r for r in self.package_relationships.iterchildren(RELATIONSHIP)
                    if _rel_kind(r) == "officeDocument" and r.get("TargetMode") != "External")
        self.main_part, _ = resolve_target("", main.attrib["Target"])
        self.presentation = self._xml(self.main_part)
        self.main_relationships = self._xml(_rel_part(self.main_part))
        self.listed = [slide for node in self.presentation if _local(node) == "sldIdLst"
                       for slide in node if _local(slide) == "sldId"]
        self.prefix = self.listed[:slide_limit]
        self.selected_ids = {_slide_rid(slide) for slide in self.prefix}
        targets = {node.attrib["Id"]: node for node in self.main_relationships.iterchildren(RELATIONSHIP)}
        self.selected = []
        for slide in self.prefix:
            target = targets[_slide_rid(slide)]
            if target.get("TargetMode") == "External" or _rel_kind(target) != "slide":
                raise ValueError("Slide relationship must target an internal slide part.")
            part, _ = resolve_target(self.main_part, target.attrib["Target"])
            self.selected.append(part)

    def _xml(self, name):
        info = self.archive.getinfo(name)
        check_xml_bytes(info.file_size, self.xml_limit)
        root = etree.fromstring(self.archive.read(info), etree.XMLParser(resolve_entities=False, no_network=True))
        if root.getroottree().docinfo.doctype:
            raise ValueError("Presentation package XML must not declare a document type.")
        return root

    def hidden_slides(self):
        return [index for index, part in enumerate(self.selected, 1) if self._xml(part).get("show", "1") == "0"]

    def _admitted_members(self):
        from pptx.opc.packuri import PackURI

        content_types = self._xml(CONTENT_TYPES)
        overrides = {node.attrib["PartName"].lower(): node.attrib["ContentType"]
                     for node in content_types if _local(node) == "Override"}
        defaults = {node.attrib["Extension"].lower(): node.attrib["ContentType"]
                    for node in content_types if _local(node) == "Default"}
        infos = {info.filename: info for info in self.archive.infolist()}
        slide_numbers = {part: index for index, part in enumerate(self.selected, 1)}
        selected = set(slide_numbers)
        rewrites = {}
        omitted = set()
        package_rels_name, main_rels_name = _rel_part(""), _rel_part(self.main_part)
        if len(self.prefix) < len(self.listed):
            for slide in self.listed[len(self.prefix):]:
                slide.getparent().remove(slide)
            rewrites[self.main_part] = self.presentation
        for node in list(self.main_relationships.iterchildren(RELATIONSHIP)):
            if _rel_kind(node) == "slide" and node.get("Id") not in self.selected_ids:
                if node.get("TargetMode") != "External" and node.get("Target"):
                    target = PackURI.from_rel_ref(PackURI("/" + self.main_part).baseURI, node.get("Target"))
                    omitted.add(target.membername)
                self.main_relationships.remove(node)
                rewrites[main_rels_name] = self.main_relationships

        known_relationships = {package_rels_name: self.package_relationships, main_rels_name: self.main_relationships}
        members = {CONTENT_TYPES}
        pending = [""]
        visited = set()
        while pending:
            owner = pending.pop()
            if owner in visited:
                continue
            visited.add(owner)
            rel_name = _rel_part(owner)
            if rel_name not in infos:
                continue
            members.add(rel_name)
            root = known_relationships.get(rel_name)
            if root is None:
                root = self._xml(rel_name)
            base = PackURI("/" + owner).baseURI
            for relation in root.iterchildren(RELATIONSHIP):
                if relation.get("TargetMode") == "External":
                    continue
                target = PackURI.from_rel_ref(base, relation.attrib["Target"])
                name = target.membername
                if name not in infos:
                    continue
                content_type = overrides.get(target.lower(), defaults.get(target.ext.lower(), ""))
                if name not in selected and (name in omitted or content_type == SLIDE_TYPE):
                    continue
                kind = _rel_kind(relation)
                if name.lower().endswith(XML_SUFFIXES) or content_type.endswith(("+xml", "/xml")) or kind in XML_RELATIONSHIPS:
                    check_xml_bytes(infos[name].file_size, self.xml_limit)
                if kind == "notesSlide" and owner in slide_numbers:
                    slide_numbers.setdefault(name, slide_numbers[owner])
                members.add(name)
                if name not in visited:
                    pending.append(name)
        return members, rewrites, slide_numbers

    def prepare(self, source, target):
        members, rewrites, slide_numbers = self._admitted_members()
        infos = self.archive.infolist()
        if not rewrites and len(members) == len(infos):
            return source, slide_numbers
        with ZipFile(target, "w", ZIP_DEFLATED) as output:
            for info in infos:
                if info.filename not in members:
                    continue
                if info.filename in rewrites:
                    data = etree.tostring(rewrites[info.filename], encoding="UTF-8", xml_declaration=True)
                    check_xml_bytes(len(data), self.xml_limit)
                    output.writestr(copy(info), data)
                else:
                    with self.archive.open(info) as source_member, output.open(copy(info), "w") as target_member:
                        copyfileobj(source_member, target_member)
        return target, slide_numbers
