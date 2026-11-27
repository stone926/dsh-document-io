import json
from pathlib import Path
import runpy
import tomllib
import unittest
from unittest.mock import patch
from urllib.parse import unquote, urlsplit

from packaging.markers import default_environment
from packaging.requirements import Requirement
from packaging.specifiers import SpecifierSet
from packaging.tags import compatible_tags, cpython_tags
from packaging.utils import canonicalize_name, parse_wheel_filename
from packaging.version import Version

WORKER = Path(__file__).resolve().parents[1]


class SetupBuildPolicyTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.project = tomllib.loads((WORKER / "pyproject.toml").read_text(encoding="utf-8"))
        cls.lock = tomllib.loads((WORKER / "uv.lock").read_text(encoding="utf-8"))
        cls.policy = json.loads((WORKER / "setup-policy.json").read_text(encoding="utf-8"))
        cls.python_minors = cls.policy["platforms"]["win32-x64"]["pythonMinors"]

    def test_dependency_ranges_include_the_locked_resolutions(self):
        packages = {canonicalize_name(p["name"]): p for p in self.lock["package"]}
        python_range = SpecifierSet(self.project["project"]["requires-python"])
        for minor in self.python_minors:
            self.assertIn(Version(f"{minor}.0"), python_range)
        self.assertNotIn(Version("3.11.0"), python_range)
        self.assertNotIn(Version("3.15.0"), python_range)
        requirements = self.project["project"]["dependencies"] + self.project["dependency-groups"]["dev"]
        for raw in requirements:
            requirement = Requirement(raw)
            package = packages[canonicalize_name(requirement.name)]
            self.assertIn(Version(package["version"]), requirement.specifier)

    def test_locked_production_dependencies_have_compatible_hashed_wheels(self):
        self.assertIn("--no-build", self.policy["uv"]["verifiedProductionFlags"])
        production_closure = runpy.run_path(str(WORKER / "verify-environment.py"))["production_closure"]
        packages = {(canonicalize_name(p["name"]), p["version"]): p for p in self.lock["package"]}
        for minor in self.python_minors:
            python = tuple(map(int, minor.split(".")))
            interpreter = f"cp{python[0]}{python[1]}"
            platforms = ["win_amd64"]
            supported = set(cpython_tags(python, [interpreter], platforms))
            supported.update(compatible_tags(python, interpreter, platforms))
            environment = {
                **default_environment(), "sys_platform": "win32", "os_name": "nt",
                "platform_system": "Windows", "platform_machine": "AMD64",
                "platform_python_implementation": "CPython", "implementation_name": "cpython",
                "python_version": minor, "python_full_version": f"{minor}.0", "implementation_version": f"{minor}.0",
            }
            with patch("packaging.markers.default_environment", return_value=environment):
                dependencies = production_closure(self.lock)
            self.assertEqual(set(dependencies), {"defusedxml", "olefile", "packaging", "pillow"})
            for name, version in dependencies.items():
                with self.subTest(python=minor, package=name):
                    compatible = []
                    for wheel in packages[name, version].get("wheels", []):
                        filename = unquote(urlsplit(wheel["url"]).path.rsplit("/", 1)[-1])
                        wheel_name, wheel_version, _, tags = parse_wheel_filename(filename)
                        if tags & supported and wheel_name == name and wheel_version == Version(version):
                            compatible.append(wheel)
                    self.assertTrue(compatible, f"No compatible locked wheel for {name} {version}")
                    for wheel in compatible:
                        self.assertRegex(wheel["hash"], r"^sha256:[0-9a-f]{64}$")


if __name__ == "__main__":
    unittest.main()
