"""Build diff4xlsx.xlam, the Excel add-in, from the macros and ribbon.xml in this folder.

    python addin/build.py dist/diff4xlsx.xlam

An add-in is a workbook with macros in it. This writes the file directly, so that it can be
built without Excel and everything in it can be read here. The macro part follows Microsoft's
MS-OVBA and MS-CFB specifications.
"""

from __future__ import annotations

import struct
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).parent
PROJECT_ID = "{6E0C7B52-3B0B-4B5E-9C37-5D4F1A6B2C90}"
DOCUMENTS = {  # every workbook and sheet has a module, even without code
    "ThisWorkbook": "0{00020819-0000-0000-C000-000000000046}",
    "Sheet1": "0{00020820-0000-0000-C000-000000000046}",
}
REFERENCES = {
    "VBA": r"*\G{000204EF-0000-0000-C000-000000000046}#4.2#9#C:\Program Files\Common Files\Microsoft Shared"
           r"\VBA\VBA7.1\VBE7.DLL#Visual Basic For Applications",
    "Excel": r"*\G{00020813-0000-0000-C000-000000000046}#1.9#0#C:\Program Files\Microsoft Office\root\Office16"
             r"\EXCEL.EXE#Microsoft Excel 16.0 Object Library",
}


# Macros


def compress(data: bytes) -> bytes:
    """MS-OVBA 2.4.1, with a simple search for repeated text."""
    out = bytearray(b"\x01")
    for start in range(0, len(data), 4096):
        chunk = data[start : start + 4096]
        body = bytearray()
        seen: dict[bytes, list[int]] = {}
        position = 0
        while position < len(chunk):
            flags, group = 0, bytearray()
            for bit in range(8):
                if position >= len(chunk):
                    break

                bits = max(4, (position - 1).bit_length()) if position else 4
                longest, offset = 0, 0
                for earlier in seen.get(chunk[position : position + 3], ())[-50:]:
                    length = 0
                    limit = min((0xFFFF >> bits) + 3, len(chunk) - position)
                    while length < limit and chunk[earlier + length] == chunk[position + length]:
                        length += 1

                    if length > longest:
                        longest, offset = length, position - earlier

                step = 1
                if longest >= 3:
                    flags |= 1 << bit
                    group += struct.pack("<H", (offset - 1) << (16 - bits) | (longest - 3))
                    step = longest
                else:
                    group.append(chunk[position])

                for i in range(position, position + step):
                    seen.setdefault(chunk[i : i + 3], []).append(i)

                position += step

            body.append(flags)
            body += group

        if len(body) >= 4096:
            body = bytearray(chunk.ljust(4096, b"\0"))
            header = 0x3000 | 4095
        else:
            header = 0xB000 | (len(body) - 1)

        out += struct.pack("<H", header) + body

    return bytes(out)


def _encrypt(data: bytes, seed: int) -> str:
    """MS-OVBA 2.4.3.2. This isn't protection: the values say "no password, visible"."""
    key = sum(PROJECT_ID.encode()) & 0xFF
    out = [seed, seed ^ 2, seed ^ key]
    before, last, plain = out[1], out[2], key
    for byte in bytes((seed & 6) // 2) + struct.pack("<I", len(data)) + data:
        encrypted = byte ^ ((before + plain) & 0xFF)
        out.append(encrypted)
        before, last, plain = last, encrypted, byte

    return bytes(out).hex().upper()


def vbaProject(modules: dict[str, str], document_code: dict[str, str]) -> bytes:
    def record(number: int, data: bytes) -> bytes:
        return struct.pack("<HI", number, len(data)) + data

    def both(number: int, unicode_number: int, text: str) -> bytes:
        return record(number, text.encode("cp1252")) + record(unicode_number, text.encode("utf-16-le"))

    sources = {
        name: f'Attribute VB_Name = "{name}"\r\nAttribute VB_Base = "{base}"\r\n'
              "Attribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\n"
              "Attribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\n"
              "Attribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = True\r\n" + document_code.get(name, "")
        for name, base in DOCUMENTS.items()
    } | modules

    info = record(0x01, struct.pack("<I", 3)) + record(0x02, struct.pack("<I", 0x409))
    info += record(0x14, struct.pack("<I", 0x409)) + record(0x03, struct.pack("<H", 1252))
    info += record(0x04, b"diff4xlsx") + both(0x05, 0x40, "") + record(0x06, b"") + record(0x3D, b"")
    info += record(0x07, bytes(4)) + record(0x08, bytes(4)) + struct.pack("<HIIH", 0x09, 4, 1, 1)
    info += both(0x0C, 0x3C, "")
    for name, library in REFERENCES.items():
        path = library.encode("cp1252")
        info += both(0x16, 0x3E, name) + record(0x0D, struct.pack("<I", len(path)) + path + bytes(6))

    info += record(0x0F, struct.pack("<H", len(sources))) + record(0x13, b"\xff\xff")
    for name in sources:
        info += both(0x19, 0x47, name) + both(0x1A, 0x32, name) + both(0x1C, 0x48, "")
        info += record(0x31, bytes(4)) + record(0x1E, bytes(4)) + record(0x2C, b"\xff\xff")
        info += record(0x22 if name in DOCUMENTS else 0x21, b"") + record(0x2B, b"")

    info += record(0x10, b"")

    lines = [f'ID="{PROJECT_ID}"', *(f"Document={name}/&H00000000" for name in DOCUMENTS)]
    lines += [f"Module={name}" for name in modules]
    lines += ['Name="diff4xlsx"', 'HelpContextID="0"', 'VersionCompatible32="393222000"']
    lines += [f'CMG="{_encrypt(bytes(4), 0x15)}"', f'DPB="{_encrypt(bytes(1), 0x2A)}"', f'GC="{_encrypt(b"\xff", 0x3F)}"']
    lines += ["", "[Host Extender Info]", "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000"]
    lines += ["", "[Workspace]", *(f"{name}=0, 0, 0, 0, C" for name in sources), ""]

    names = b"".join(n.encode("cp1252") + b"\0" + n.encode("utf-16-le") + b"\0\0" for n in sources) + b"\0\0"
    streams = {name: compress(text.encode("cp1252")) for name, text in sources.items()}
    # Version FFFF tells Excel that there is no compiled code yet, only the source.
    streams |= {"_VBA_PROJECT": b"\xcc\x61\xff\xff\x00\x00\x00", "dir": compress(info)}

    return compoundFile({"PROJECT": "\r\n".join(lines).encode("cp1252"), "PROJECTwm": names}, "VBA", streams)


# MS-CFB, a small file system in a file

FREE, END, FAT_SECTOR = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD


def compoundFile(top: dict[str, bytes], folder: str, inside: dict[str, bytes]) -> bytes:
    """Streams in the root and in one folder."""
    entries: list[dict] = [{"name": "Root Entry", "kind": 5, "data": b""}]

    def add(items: list[dict]) -> int:
        """Append the entries of one folder as a balanced tree. Returns its top."""
        items = sorted(items, key=lambda e: (len(e["name"]), e["name"].upper()))
        first = len(entries)
        entries.extend(items)
        depth = len(items).bit_length()

        def tree(low: int, high: int, level: int) -> int:
            if low >= high:
                return FREE

            middle = (low + high) // 2
            entry = entries[first + middle]
            entry["left"], entry["right"] = tree(low, middle, level + 1), tree(middle + 1, high, level + 1)
            entry["black"] = level < depth or depth == 1

            return first + middle

        return tree(0, len(items), 1)

    storage = {"name": folder, "kind": 1, "data": b""}
    entries[0]["child"] = add([{"name": n, "kind": 2, "data": d} for n, d in top.items()] + [storage])
    storage["child"] = add([{"name": n, "kind": 2, "data": d} for n, d in inside.items()])

    sectors: list[bytes] = []
    fat: list[int] = []

    def store(data: bytes) -> int:
        """Append a chain of 512-byte sectors. Returns the first."""
        if not data:
            return END

        first, count = len(sectors), -(-len(data) // 512)
        for i in range(count):
            sectors.append(data[i * 512 : (i + 1) * 512].ljust(512, b"\0"))
            fat.append(first + i + 1 if i + 1 < count else END)

        return first

    mini, mini_fat = bytearray(), []
    for entry in entries[1:]:
        data = entry["data"]
        if entry["kind"] != 2:
            entry["start"] = 0
        elif len(data) >= 4096:
            entry["start"] = store(data)
        else:  # small streams share sectors, in pieces of 64 bytes
            entry["start"], count = len(mini_fat), -(-len(data) // 64)
            mini_fat += [entry["start"] + i + 1 for i in range(count - 1)] + [END]
            mini += data.ljust(count * 64, b"\0")

    entries[0]["start"], entries[0]["data"] = store(bytes(mini)), bytes(mini)
    packed = struct.pack(f"<{len(mini_fat)}I", *mini_fat)
    mini_fat_start = store(packed.ljust(-(-len(packed) // 512) * 512, b"\xff"))

    directory = b""
    for entry in entries:
        name = entry["name"].encode("utf-16-le") + b"\0\0"
        directory += name.ljust(64, b"\0") + struct.pack("<HBB", len(name), entry["kind"], entry.get("black", True))
        directory += struct.pack("<III", entry.get("left", FREE), entry.get("right", FREE), entry.get("child", FREE))
        directory += bytes(36) + struct.pack("<IQ", entry["start"], len(entry["data"]))

    while len(directory) % 512:
        directory += bytes(68) + struct.pack("<III", FREE, FREE, FREE) + bytes(48)

    directory_start = store(directory)

    fat_sectors = 1
    while fat_sectors * 128 < len(fat) + fat_sectors:
        fat_sectors += 1

    fat_start = len(sectors)
    fat += [FAT_SECTOR] * fat_sectors
    table = struct.pack(f"<{len(fat)}I", *fat).ljust(fat_sectors * 512, b"\xff")
    header = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(16) + struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + bytes(6)
    header += struct.pack("<IIIIIIIII", 0, fat_sectors, directory_start, 0, 4096, mini_fat_start,
                          -(-len(packed) // 512), END, 0)
    header += struct.pack("<109I", *(fat_start + i if i < fat_sectors else FREE for i in range(109)))

    return header + b"".join(sectors) + table


# The add-in

_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
_OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PACKAGE = "http://schemas.openxmlformats.org/package/2006"
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _relationships(*items: tuple[str, str, str]) -> str:
    rows = "".join(f'<Relationship Id="{i}" Type="{kind}" Target="{target}"/>' for i, kind, target in items)
    return f'{_XML}<Relationships xmlns="{_PACKAGE}/relationships">{rows}</Relationships>'


def build(path: Path) -> None:
    def code(name: str) -> str:
        return "\r\n".join((HERE / name).read_text(encoding="utf-8").splitlines()) + "\r\n"

    macros = vbaProject({"Compare": code("Compare.bas")}, {"ThisWorkbook": code("ThisWorkbook.cls")})
    parts: dict[str, str | bytes] = {
        "[Content_Types].xml": f'{_XML}<Types xmlns="{_PACKAGE}/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
        '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.addin.macroEnabled.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
        "_rels/.rels": _relationships(
            ("rId1", f"{_OFFICE}/officeDocument", "xl/workbook.xml"),
            ("rId2", "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility", "customUI/customUI.xml"),
        ),
        "xl/workbook.xml": f'{_XML}<workbook xmlns="{_MAIN}" xmlns:r="{_OFFICE}"><workbookPr codeName="ThisWorkbook"/>'
        '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": _relationships(
            ("rId1", f"{_OFFICE}/worksheet", "worksheets/sheet1.xml"),
            ("rId2", "http://schemas.microsoft.com/office/2006/relationships/vbaProject", "vbaProject.bin"),
        ),
        "xl/worksheets/sheet1.xml": f'{_XML}<worksheet xmlns="{_MAIN}"><sheetPr codeName="Sheet1"/><sheetData/></worksheet>',
        "xl/vbaProject.bin": macros,
        "customUI/customUI.xml": _XML + (HERE / "ribbon.xml").read_text(encoding="utf-8"),
        "customUI/_rels/customUI.xml.rels": _relationships(("icon", f"{_OFFICE}/image", "images/icon.png")),
        "customUI/images/icon.png": (HERE / "icon.png").read_bytes(),
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            # A fixed date makes every build of the same source identical.
            archive.writestr(zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)), data, zipfile.ZIP_DEFLATED)


if __name__ == "__main__":
    target = Path(sys.argv[1] if len(sys.argv) > 1 else HERE.parent / "dist" / "diff4xlsx.xlam")
    build(target)
    print(f"Built {target}")
