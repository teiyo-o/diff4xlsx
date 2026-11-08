"""Read VBA macros, from an Excel file or an exported .bas, .cls or .frm file.

The code is only read as text. Nothing here can run it. Excel keeps it compressed in
xl/vbaProject.bin, in the format that Microsoft documents as [MS-OVBA].
"""

from __future__ import annotations

import io
import re
import struct
import zipfile
from pathlib import Path

import olefile

from .loader import read_file
from .model import LoadError
from .text_formats import decode

CODE_SUFFIXES = {".bas", ".cls", ".frm", ".vba"}


def load_macros(path: str | Path) -> dict[str, str]:
    """Return the code of every macro module by name. Empty if the file has no macros."""
    path = Path(path)
    data = read_file(path)
    try:
        if data.startswith(b"PK"):
            with zipfile.ZipFile(io.BytesIO(data)) as archive:
                names = [n for n in archive.namelist() if n.lower().endswith("vbaproject.bin")]
                return read_project(archive.read(names[0])) if names else {}
        # An old .xls file is itself such a container, with the macros next to the sheets.
        return read_project(data) if data.startswith(olefile.MAGIC) else {}
    except Exception as error:  # damaged files fail in many ways
        raise LoadError(f"The macros in {path.name} can't be read: {error}") from error


def load_code_file(path: str | Path) -> str:
    """Return the code of an exported macro file."""
    return _visible_code(decode(read_file(path)))


def read_project(data: bytes) -> dict[str, str]:
    """Return the modules of a vbaProject.bin."""
    with olefile.OleFileIO(io.BytesIO(data)) as ole:
        paths = ole.listdir()
        folder = next((p[:-1] for p in paths if [s.lower() for s in p[-2:]] == ["vba", "dir"]), None)
        if folder is None:
            return {}
        codepage, modules = _read_dir(decompress(ole.openstream([*folder, "dir"]).read()))
        code = {}
        for name, stream, offset in modules:
            source = decompress(ole.openstream([*folder, stream]).read()[offset:])
            code[name] = _visible_code(_decode(source, codepage))
        return code


def _read_dir(data: bytes) -> tuple[int, list[tuple[str, str, int]]]:
    """Return the code page and each module's name, stream and code position."""
    codepage, modules = 1252, []
    name = stream = ""
    position = 0
    while position + 6 <= len(data):
        kind, size = struct.unpack_from("<HI", data, position)
        if kind == 0x0009:  # the version record is 2 bytes longer than it says
            size = 6
        value = data[position + 6 : position + 6 + size]
        position += 6 + size
        if kind == 0x0003:
            codepage = struct.unpack("<H", value)[0]
        elif kind == 0x0019:
            name = stream = _decode(value, codepage)
        elif kind == 0x0047:
            name = value.decode("utf-16-le")
        elif kind == 0x001A:
            stream = _decode(value, codepage)
        elif kind == 0x0032:
            stream = value.decode("utf-16-le")
        elif kind == 0x0031:
            modules.append((name, stream, struct.unpack("<I", value)[0]))
        elif kind == 0x0010:  # the end
            break
    return codepage, modules


def decompress(data: bytes) -> bytes:
    """Undo the compression described in [MS-OVBA] 2.4.1."""
    if not data or data[0] != 1:
        raise ValueError("unknown compression")
    out = bytearray()
    position = 1
    while position + 2 <= len(data):
        header = struct.unpack_from("<H", data, position)[0]
        end = min(position + (header & 0x0FFF) + 3, len(data))
        position += 2
        if not header & 0x8000:  # this chunk isn't compressed
            out += data[position : position + 4096]
            position += 4096
            continue
        chunk_start = len(out)
        while position < end:
            flags = data[position]
            position += 1
            for bit in range(8):
                if position >= end:
                    break
                if not flags >> bit & 1:
                    out.append(data[position])
                    position += 1
                    continue
                # Repeat earlier text. How the two bytes split into distance and
                # length depends on how much of the chunk is already written.
                token = struct.unpack_from("<H", data, position)[0]
                position += 2
                bits = max((len(out) - chunk_start - 1).bit_length(), 4)
                length = (token & 0xFFFF >> bits) + 3
                start = len(out) - (token >> 16 - bits) - 1
                if start < chunk_start:
                    raise ValueError("damaged macro code")
                for index in range(start, start + length):  # may overlap its own output
                    out.append(out[index])
    return bytes(out)


def _decode(data: bytes, codepage: int) -> str:
    encoding = {10000: "mac_roman", 65001: "utf-8"}.get(codepage, f"cp{codepage}")
    try:
        return data.decode(encoding, errors="replace")
    except LookupError:
        return data.decode("latin-1")


def _visible_code(text: str) -> str:
    """Drop what the VBA editor hides, so that line numbers match the ones it shows."""
    lines = text.splitlines()
    if lines and lines[0].upper().startswith("VERSION "):  # the header of .cls and .frm files
        first = next((i for i, line in enumerate(lines) if line.startswith("Attribute ")), 0)
        lines = lines[first:]
    return "\n".join(line for line in lines if not re.match(r"Attribute [\w.]+ = ", line))
