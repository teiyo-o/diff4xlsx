"""The comparison helper for Excel on Windows and macOS.

Windows also uses this program to install the tab. Mac installation uses Install.command.
"""

from __future__ import annotations

import os
import shutil
import sys
import tempfile
from pathlib import Path

from diff4xlsx.files import compareFiles
from diff4xlsx.model import LoadError

ADDIN = "diff4xlsx.xlam"
ENGINE = "diff4xlsx.exe"
YES, NO = 6, 7


def main(argv: list[str] | None = None) -> int:
    args = sys.argv[1:] if argv is None else argv
    if args == ["--version"]:
        from diff4xlsx import __version__
        print(f"diff4xlsx {__version__}")
        return 0

    if len(args) == 4 and args[0] in ("--from-excel", "--from-mac"):
        old, new, folder = map(Path, args[1:])
        if args[0] == "--from-excel":
            return compare(old, new, folder)

        code = compareMac(old, new, folder)

        # AppleScript treats any nonzero exit as a shell failure. Send the
        # comparison status and Unicode message back together instead.
        message = (folder / "message.txt").read_text(encoding="utf-16")
        sys.stdout.buffer.write(f"{code}:{message}".encode("utf-8"))
        return 0

    if sys.platform == "darwin":
        return 2

    if args == ["--install"]:
        return _setup(install, "", quiet=True)

    if args == ["--uninstall"]:
        return _setup(uninstall, "", quiet=True)

    if not args:
        return welcome()

    _show("Open this program without any options to add the Compare tab to Excel.")

    return 2


# Comparing


def compareMac(old: Path, new: Path, folder: Path) -> int:
    """A full read asks OneDrive to download online-only files through macOS."""
    cloud = any(part == "OneDrive" or part.startswith(("OneDrive-", "OneDrive - "))
                for part in old.parts[:-1])
    if not cloud or old.suffix.lower() not in {".xlsx", ".xlsm", ".xlsb", ".xls", ".ods", ".csv"}:
        return compare(old, new, folder)

    # Both the sheet and VBA readers should see the same version during sync.
    try:
        with tempfile.TemporaryDirectory(dir=folder) as staging:
            snapshot = Path(staging) / old.name
            if _copyCloudFile(old, snapshot):
                return compare(snapshot, new, folder)
    except OSError as error:
        code, message = 2, f"Cannot prepare a temporary copy: {error}"
    else:
        # Only Excel can retry through its signed-in account.
        code, message = 3, "OneDrive file unavailable."

    (folder / "message.txt").write_text(message, encoding="utf-16")
    return code


def _copyCloudFile(old: Path, snapshot: Path) -> bool:
    """Retry source read failures through Excel, never output or parsing errors."""
    try:
        source = old.open("rb")
    except OSError:
        return False

    with source, snapshot.open("wb") as target:
        while True:
            try:
                block = source.read(1024 * 1024)
            except OSError:
                return False

            if not block:
                return target.tell() > 0

            target.write(block)


def compare(old: Path, new: Path, folder: Path) -> int:
    """0 no differences, 1 differences, 2 error. The add-in picks up its files in `folder`:

    message.txt, what to tell the user, and compared.xlsx with both versions side by side.
    """
    try:
        result = compareFiles(old, new)
        if result.changes:
            result.save(folder / "compared.xlsx")

        code, text = int(bool(result.changes)), " ".join([summary(result), *result.notes])
    except LoadError as error:
        code, text = 2, str(error)
    except MemoryError:
        code, text = 2, "These files are too large for this computer's memory."
    except Exception as error:  # there is no console to print it to
        code, text = 2, f"Something went wrong: {type(error).__name__}: {error}"

    (folder / "message.txt").write_text(text, encoding="utf-16")

    return code


def summary(result) -> str:
    edits = [c for c in result.changes if not c.knock_on]
    text = f"{len(edits):,} change{'' if len(edits) == 1 else 's'} found"
    if checks := sum(c.warning for c in edits):
        text += f", {checks:,} worth checking (orange)"

    return text + "."


# Adding it to Excel


def places() -> tuple[Path, Path]:
    """Where the program and the add-in go. Excel opens and trusts whatever is in XLSTART."""
    return (
        Path(os.environ["LOCALAPPDATA"], "diff4xlsx", ENGINE),
        Path(os.environ["APPDATA"], "Microsoft", "Excel", "XLSTART", ADDIN),
    )


def install() -> None:
    engine, addin = places()
    bundled = Path(getattr(sys, "_MEIPASS", ""), ADDIN)
    for source, target in ((Path(sys.executable), engine), (bundled, addin)):
        target.parent.mkdir(parents=True, exist_ok=True)
        if source.resolve() != target.resolve():
            shutil.copyfile(source, target)  # without the "downloaded" mark that makes Excel block macros


def uninstall() -> None:
    engine, addin = places()
    addin.unlink(missing_ok=True)
    try:
        engine.unlink(missing_ok=True)
        engine.parent.rmdir()
    except OSError:
        pass  # it can't delete itself while it runs; without the add-in nothing uses it


def welcome() -> int:
    _, addin = places()
    if not addin.exists():
        return _setup(install, "Excel now has a Compare tab.\n\nOpen the newer version of a workbook, "
                               "click Compare with older version and choose the older file.")

    answer = _show("The Compare tab is already in Excel.\n\nYes: update it with this version\nNo: remove it from Excel", 0x23)
    if answer == YES:
        return _setup(install, "The Compare tab was updated.")

    if answer == NO:
        return _setup(uninstall, "The Compare tab was removed from Excel.")

    return 0


def _setup(step, done: str, quiet: bool = False) -> int:
    try:
        step()
    except PermissionError:
        text, code = "Excel is using the Compare tab. Close all Excel windows and try again.", 2
    except OSError as error:
        text, code = f"It didn't work: {error}", 2
    else:
        text, code = done, 0

    if not quiet:
        _show(text, 0x40 if code == 0 else 0x30)

    return code


def _show(text: str, look: int = 0x40) -> int:
    import ctypes

    return ctypes.windll.user32.MessageBoxW(None, text, "diff4xlsx", look | 0x10000)


if __name__ == "__main__":
    sys.exit(main())
