"""Guard against shipping tests or making pytest a runtime dependency."""
from email.parser import BytesParser
from pathlib import Path, PurePosixPath
import tarfile
import zipfile

import pytest

DIST = Path(__file__).resolve().parents[1] / "dist"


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
        assert not {"tests", "test", ".pytest_cache", "__pycache__", ".venv"} & set(path.parts)
        assert not path.name.startswith("test_") and not path.name.endswith("_test.py")
    requirements = BytesParser().parsebytes(metadata).get_all("Requires-Dist", [])
    assert not any("pytest" in dep.lower() for dep in requirements)
