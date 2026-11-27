import importlib
import importlib.metadata
import io
import json
from pathlib import Path
import site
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

    def binary_workbook(olefile):
        assert callable(olefile.OleFileIO)
        assert not olefile.isOleFile(io.BytesIO(b"not a compound file"))

    def presentation(pptx):
        source = Path(sys.argv[3])
        document = pptx.Presentation()
        slide = document.slides.add_slide(document.slide_layouts[1])
        slide.shapes.title.text = "docio isolated presentation"
        document.save(source)

    check("workbook", ["olefile"], binary_workbook)
    check("word", ["lxml.etree", "olefile", "defusedxml"], lambda etree, *_: etree.fromstring(b"<document>docio</document>"))
    check("structured", ["pptx"], presentation)
    print(json.dumps({"capabilities": capabilities, "distributions": sorted(distributions, key=lambda item: item["name"])}))


if __name__ == "__main__":
    main()
