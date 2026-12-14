"""What the Excel add-in gets from the program, and the add-in file itself."""

import importlib.util
import io
import re
import zipfile
from pathlib import Path

import olefile
import openpyxl
import pytest

from diff4xlsx import excel
from diff4xlsx.sidebyside import CORNER_NAME, LIST_NAME
from diff4xlsx.vba import loadMacros

ROOT = Path(__file__).parent.parent
SAMPLES = ROOT / "samples"

spec = importlib.util.spec_from_file_location("build_addin", ROOT / "addin" / "build.py")
build_addin = importlib.util.module_from_spec(spec)
spec.loader.exec_module(build_addin)


def run(folder, old, new):
    code = excel.main(["--from-excel", str(old), str(new), str(folder)])
    return code, (folder / "message.txt").read_text(encoding="utf-16")


def testComparing(tmp_path):
    old, new = SAMPLES / "budget_old.xlsx", SAMPLES / "budget_new.xlsx"
    assert run(tmp_path, old, old)[0] == 0 and not (tmp_path / "compared.xlsx").exists()
    assert run(tmp_path, old, new) == (1, "5 changes found, 1 worth checking (orange).")
    book = openpyxl.load_workbook(tmp_path / "compared.xlsx")
    # The names by which the add-in finds its way
    code = (ROOT / "addin" / "Compare.bas").read_text(encoding="utf-8")
    assert f'"{LIST_NAME}"' in code and LIST_NAME in book.defined_names
    assert f'"{CORNER_NAME}"' in code and CORNER_NAME in book["Budget"].defined_names
    assert CORNER_NAME not in book["Changes"].defined_names


def testBrokenFile(tmp_path):
    broken = tmp_path / "broken.xlsx"
    broken.write_text("x")
    code, message = run(tmp_path, broken, SAMPLES / "budget_new.xlsx")
    assert code == 2 and "damaged or not a spreadsheet" in message


# The add-in file


@pytest.fixture(scope="module")
def addin(tmp_path_factory):
    path = tmp_path_factory.mktemp("addin") / "diff4xlsx.xlam"
    build_addin.build(path)
    return path


def testAddinHoldsTheMacros(addin):
    macros = loadMacros(addin)
    code = (ROOT / "addin" / "Compare.bas").read_text(encoding="utf-8")
    assert macros["Compare"].split() == code.split("\n", 1)[1].split()
    assert "App_SheetSelectionChange" in macros["ThisWorkbook"]


def testEveryButtonHasAMacro(addin):
    with zipfile.ZipFile(addin) as archive:
        ribbon = archive.read("customUI/customUI.xml").decode()
        names = set(archive.namelist())

    code = loadMacros(addin)["Compare"]
    actions = re.findall(r'onAction="(\w+)"', ribbon)
    assert len(actions) == 6
    assert 'getVisible="showLinkButton"' in ribbon
    assert "Public Sub showLinkButton(" in code
    for action in actions:
        assert f"Public Sub {action}(control As Object)" in code

    assert {"customUI/images/icon.png", "customUI/_rels/customUI.xml.rels"} <= names


def testMacroStorageIsSound(addin):
    with zipfile.ZipFile(addin) as archive:
        ole = olefile.OleFileIO(io.BytesIO(archive.read("xl/vbaProject.bin")), raise_defects=olefile.DEFECT_INCORRECT)

    assert {"/".join(entry) for entry in ole.listdir()} == {
        "PROJECT", "PROJECTwm", "VBA/_VBA_PROJECT", "VBA/dir", "VBA/Compare", "VBA/ThisWorkbook", "VBA/Sheet1",
    }
    assert not ole.parsing_issues


@pytest.mark.parametrize("data", [b"", b"a", b"abc" * 3000, bytes(range(256)) * 40, b"\r\n    End If" * 900])
def testCompression(data):
    from diff4xlsx.vba import decompress

    assert decompress(build_addin.compress(data)) == data


# Adding it to Excel


def testInstallAndUninstall(tmp_path, monkeypatch):
    bundle = tmp_path / "bundle"
    bundle.mkdir()
    (bundle / excel.ADDIN).write_text("add-in")
    program = tmp_path / "download.exe"
    program.write_text("program")
    monkeypatch.setattr(excel.sys, "platform", "win32")
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))
    monkeypatch.setenv("APPDATA", str(tmp_path / "roaming"))
    monkeypatch.setattr(excel.sys, "_MEIPASS", str(bundle), raising=False)
    monkeypatch.setattr(excel.sys, "executable", str(program))
    said = []
    monkeypatch.setattr(excel, "_show", lambda text, look=0: said.append(text) or excel.NO)
    engine, addin = excel.places()
    assert excel.main([]) == 0 and "now has a Compare tab" in said[-1]
    assert engine.read_text() == "program" and addin.read_text() == "add-in"
    assert excel.main([]) == 0 and "removed" in said[-1]
    assert not engine.exists() and not addin.exists()


@pytest.mark.parametrize("name, status", [("new", "1"), ("old", "0"), ("missing", "2")])
def testMacReply(tmp_path, capsys, name, status):
    folder = tmp_path / "O'Brien & Co"
    folder.mkdir()
    old = SAMPLES / "budget_old.xlsx"
    new = SAMPLES / f"budget_{name}.xlsx"
    assert excel.main(["--from-mac", str(old), str(new), str(folder)]) == 0
    reply = capsys.readouterr().out
    assert reply == status + ":" + (folder / "message.txt").read_text(encoding="utf-16")
    assert (folder / "compared.xlsx").exists() == (status == "1")
    if status == "1":
        assert reply[2:].startswith("5 changes found")


def testMacBridge(addin):
    code = loadMacros(addin)["Compare"]
    script = (ROOT / "addin/mac/diff4xlsx.applescript").read_text()
    handlers = re.findall(r'AppleScriptTask\(MAC_SCRIPT, "(\w+)"', code)
    assert set(handlers) == {"pickOlder", "pickLink", "makeFolder", "compareFiles"}
    for handler in handlers:
        assert f"on {handler}(" in script

    assert 'Private Const MAC_SCRIPT As String = "diff4xlsx.scpt"' in code
    assert " --from-mac" in script


@pytest.mark.parametrize("account", ["OneDrive", "OneDrive-Personal", "OneDrive - Team"])
def testMacOneDriveSnapshot(tmp_path, account, monkeypatch):
    old = tmp_path / "Library" / "CloudStorage" / account / "O'Brien – old.xlsx"
    old.parent.mkdir(parents=True)
    old.write_bytes((SAMPLES / "budget_old.xlsx").read_bytes())
    original = excel.compareFiles

    def checkSnapshot(snapshot, new):
        assert snapshot.parent.parent == tmp_path
        assert snapshot.name == old.name
        assert snapshot.read_bytes() == old.read_bytes()
        return original(snapshot, new)

    monkeypatch.setattr(excel, "compareFiles", checkSnapshot)
    assert excel.compareMac(old, SAMPLES / "budget_new.xlsx", tmp_path) == 1
    assert {p.name for p in tmp_path.iterdir()} == {"Library", "message.txt", "compared.xlsx"}


@pytest.mark.parametrize("content, code", [(None, 3), (b"", 3), (b"broken", 2)])
def testMacOneDriveRetry(tmp_path, capsys, content, code):
    old = tmp_path / "OneDrive-Personal" / "old.xlsx"
    old.parent.mkdir()
    if content is not None:
        old.write_bytes(content)

    new = SAMPLES / "budget_new.xlsx"
    assert excel.main(["--from-mac", str(old), str(new), str(tmp_path)]) == 0
    assert capsys.readouterr().out.startswith(f"{code}:")
    assert not (tmp_path / "compared.xlsx").exists()
    assert {p.name for p in tmp_path.iterdir()} == {"OneDrive-Personal", "message.txt"}


def testMacOneDriveWriteError(tmp_path, monkeypatch):
    def diskFull(old, snapshot):
        raise OSError("Disk full")

    monkeypatch.setattr(excel, "_copyCloudFile", diskFull)
    old = tmp_path / "OneDrive" / "old.xlsx"
    assert excel.compareMac(old, SAMPLES / "budget_new.xlsx", tmp_path) == 2
    assert "Disk full" in (tmp_path / "message.txt").read_text(encoding="utf-16")
