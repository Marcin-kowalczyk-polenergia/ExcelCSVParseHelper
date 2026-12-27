"""Release checks run in the checkout against built artifacts."""
import json
from importlib.metadata import distribution
from email.parser import BytesParser
from pathlib import Path, PurePosixPath
import tarfile
import zipfile

import pytest
import ExcelCSVParseHelper as helper

DIST = Path(__file__).resolve().parents[1] / "dist"


def test_installed_distribution():
    package = distribution("ExcelCSVParseHelper")
    manifest = Path(__file__).resolve().parents[1] / ".release-please-manifest.json"
    expected_version = json.loads(manifest.read_text(encoding="utf-8"))["."]
    assert package.version == expected_version
    assert Path(helper.__file__).resolve() == Path(
        package.locate_file("ExcelCSVParseHelper/__init__.py")
    ).resolve()


@pytest.mark.parametrize("suffix", ["whl", "tar.gz"])
def test_distribution_contents(suffix):
    artifact, = DIST.glob(f"*.{suffix}")
    if suffix == "whl":
        with zipfile.ZipFile(artifact) as wheel:
            files = wheel.namelist()
            metadata = wheel.read(next(n for n in files if n.endswith(".dist-info/METADATA")))
    else:
        with tarfile.open(artifact) as archive:
            files = [m.name.split("/", 1)[1] for m in archive if m.isfile()]
            metadata = archive.extractfile(artifact.name[:-7] + "/PKG-INFO").read()
    assert "ExcelCSVParseHelper/core.py" in files
    assert "ExcelCSVParseHelper/legacy.py" in files
    for name in files:
        path = PurePosixPath(name)
        assert not {".pytest_cache", "__pycache__", ".venv"} & set(path.parts)
        if suffix == "whl":
            assert not {"tests", "test"} & set(path.parts)
            assert not path.name.startswith("test_") and not path.name.endswith("_test.py")
    if suffix == "tar.gz":
        root = DIST.parent
        expected = {p.relative_to(root).as_posix() for p in (root / "tests").rglob("*.py")}
        assert {n for n in files if n.startswith("tests/")} == expected
    assert not any(n.startswith(("ci/", ".github/")) for n in files)
    headers = BytesParser().parsebytes(metadata)
    assert headers["License-Expression"] == "MIT"
    requirements = headers.get_all("Requires-Dist", [])
    assert not any("pytest" in dep.lower() for dep in requirements)
