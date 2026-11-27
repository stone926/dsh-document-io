import importlib
import importlib.metadata
import io
import json
from pathlib import Path
import site
import struct
import sys
import tomllib
from packaging.requirements import Requirement
from packaging.specifiers import SpecifierSet
from packaging.version import Version


def production_closure(lock):
    from packaging.markers import Marker, default_environment
    from packaging.utils import canonicalize_name
    environment = default_environment()
    packages = lock["package"]
    expected = {}
    visited = set()

    def enabled(marker, extras=()):
        return not marker or any(Marker(marker).evaluate({**environment, "extra": extra}) for extra in (extras or ("",)))

    def visit(dependency):
        name = canonicalize_name(dependency["name"])
        candidates = [package for package in packages if canonicalize_name(package["name"]) == name
                      and ("version" not in dependency or package["version"] == dependency["version"])
                      and ("source" not in dependency or package.get("source") == dependency["source"])
                      and (not package.get("resolution-markers") or any(enabled(marker) for marker in package["resolution-markers"]))]
        if len(candidates) != 1:
            raise RuntimeError("Ambiguous or missing production lock entry")
        package = candidates[0]
        extras = tuple(sorted(dependency.get("extra", [])))
        key = (name, package["version"], extras)
        if key in visited:
            return
        visited.add(key)
        if "virtual" not in package.get("source", {}):
            if name in expected and expected[name] != package["version"]:
                raise RuntimeError("Conflicting locked production versions")
            expected[name] = package["version"]
        edges = list(package.get("dependencies", []))
        for extra in extras:
            edges.extend(package.get("optional-dependencies", {}).get(extra, []))
        for edge in edges:
            if enabled(edge.get("marker"), extras):
                visit(edge)

    visit({"name": "dsh-document-worker"})
    return expected


def inside(path, root):
    return Path(path).resolve().is_relative_to(root)


def write_binary_document(path):
    def directory_entry(name, kind, start, size, right=0xFFFFFFFF, child=0xFFFFFFFF):
        data = bytearray(128)
        label = (name + "\0").encode("utf-16le")
        data[:len(label)] = label
        struct.pack_into("<HBBIII", data, 64, len(label), kind, 1, 0xFFFFFFFF, right, child)
        struct.pack_into("<IQ", data, 116, start, size)
        return data

    text = "docio isolated binary Word"
    document, table = bytearray(4096), bytearray(4096)
    struct.pack_into("<HH", document, 0, 0xA5EC, 0x00C1)
    struct.pack_into("<H", document, 32, 14)
    struct.pack_into("<H", document, 62, 22)
    struct.pack_into("<I", document, 76, len(text) + 1)
    struct.pack_into("<H", document, 152, 93)
    body = (text + "\r").encode("utf-16le")
    document[2048:2048 + len(body)] = body
    clx = struct.pack("<BIIIHIH", 2, 16, 0, len(text) + 1, 0, 2048, 0)
    table[:len(clx)] = clx
    struct.pack_into("<II", document, 154 + 33 * 8, 0, len(clx))

    end, free = 0xFFFFFFFE, 0xFFFFFFFF
    header = bytearray(512)
    header[:8] = bytes.fromhex("d0cf11e0a1b11ae1")
    struct.pack_into("<HHHHH", header, 24, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into("<IIIIIIII", header, 44, 1, 1, 0, 4096, end, 0, end, 0)
    struct.pack_into("<109I", header, 76, 0, *([free] * 108))
    fat = struct.pack("<128I", 0xFFFFFFFD, end, *range(3, 10), end, *range(11, 18), end, *([free] * 110))
    directory = directory_entry("Root Entry", 5, end, 0, child=1)
    directory += directory_entry("WordDocument", 2, 2, len(document), right=2)
    directory += directory_entry("0Table", 2, 10, len(table)) + bytes(128)
    path.write_bytes(header + fat + directory + document + table)


def main():
    venv = Path(sys.argv[1]).resolve()
    project = Path(sys.argv[2]).resolve()
    if Path(sys.prefix).resolve() != venv or sys.prefix == sys.base_prefix or site.ENABLE_USER_SITE:
        raise RuntimeError("Private venv isolation could not be verified")
    configuration = (venv / "pyvenv.cfg").read_text(encoding="utf-8").lower().replace(" ", "")
    if "include-system-site-packages=false" not in configuration:
        raise RuntimeError("System site packages are enabled")
    distributions = []
    for distribution in importlib.metadata.distributions():
        location = Path(distribution.locate_file("")).resolve()
        if not location.is_relative_to(venv):
            raise RuntimeError("A Python distribution escaped the private environment")
        distributions.append({"name": distribution.metadata["Name"], "version": distribution.version, "location": str(location)})
    project_metadata = tomllib.loads((project / "pyproject.toml").read_text(encoding="utf-8"))["project"]
    current_python = Version(".".join(str(part) for part in sys.version_info[:3]))
    if current_python not in SpecifierSet(project_metadata["requires-python"]):
        raise RuntimeError("The private worker interpreter is outside the declared Python compatibility range")
    dependencies = project_metadata["dependencies"]
    for raw_requirement in dependencies:
        requirement = Requirement(raw_requirement)
        installed_version = Version(importlib.metadata.version(requirement.name))
        if installed_version not in requirement.specifier:
            raise RuntimeError("A production dependency falls outside its declared compatibility range")
    from packaging.utils import canonicalize_name
    actual = {canonicalize_name(item["name"]): item["version"] for item in distributions}
    expected = production_closure(tomllib.loads((project / "uv.lock").read_text(encoding="utf-8")))
    if actual != expected:
        raise RuntimeError("Installed distributions differ from the complete production lock closure")
    capabilities = {}

    def check(name, modules, operation):
        try:
            imported = [importlib.import_module(module) for module in modules]
            if any(not getattr(module, "__file__", None) or not inside(module.__file__, venv) for module in imported):
                raise RuntimeError("Dependency import escaped the private environment")
            operation(*imported)
            capabilities[name] = {"ready": True}
        except Exception:
            capabilities[name] = {"ready": False, "reason": "Synthetic capability verification failed."}

    def binary_word(olefile, etree, image):
        source = Path(sys.argv[3])
        write_binary_document(source)
        with olefile.OleFileIO(source) as directory:
            if directory.openstream("WordDocument").read(2) != b"\xec\xa5":
                raise RuntimeError("Synthetic DOC stream is unreadable")
        if etree.fromstring(b"<document>docio</document>").text != "docio":
            raise RuntimeError("XML dependency is unreadable")
        encoded = io.BytesIO()
        image.new("RGB", (1, 1), (48, 96, 144)).save(encoded, "PNG")
        encoded.seek(0)
        with image.open(encoded) as decoded:
            if decoded.getpixel((0, 0)) != (48, 96, 144):
                raise RuntimeError("Cached image decoding could not be verified")

    check("word", ["olefile", "defusedxml.ElementTree", "PIL.Image"], binary_word)
    print(json.dumps({"capabilities": capabilities, "distributions": sorted(distributions, key=lambda item: item["name"])}))


if __name__ == "__main__":
    main()
