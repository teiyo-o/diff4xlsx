"""Every planted change in the sample files is found, and nothing else is reported."""

import importlib.util
from pathlib import Path

import pytest

from diff4xlsx import compareWorkbooks, loadWorkbook

SAMPLES = Path(__file__).parents[1] / "samples"
spec = importlib.util.spec_from_file_location("make_samples", SAMPLES / "make_samples.py")
make_samples = importlib.util.module_from_spec(spec)
spec.loader.exec_module(make_samples)


@pytest.fixture(scope="module")
def folder(tmp_path_factory):
    path = tmp_path_factory.mktemp("samples")
    make_samples.makeAll(path)
    return path


@pytest.mark.parametrize("name", make_samples.EXPECTED)
def testFindsExactlyThePlantedChanges(folder, name):
    old, new = (loadWorkbook(folder / f"{name}_{v}.xlsx") for v in ("old", "new"))
    changes = [c for c in compareWorkbooks(old, new) if not c.knock_on]
    found = [(c.sheet, c.kind, c.cell) for c in changes]
    assert len(found) == len(set(found))
    assert set(found) == make_samples.EXPECTED[name]


@pytest.mark.parametrize("name", make_samples.EXPECTED)
@pytest.mark.parametrize("version", ["old", "new"])
def testFileComparedWithItselfHasNoChanges(folder, name, version):
    book = loadWorkbook(folder / f"{name}_{version}.xlsx")
    assert compareWorkbooks(book, book) == []
