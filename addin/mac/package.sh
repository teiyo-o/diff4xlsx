#!/bin/bash
# Run from the project root on the Mac that will build the native helper.
set -eu
arch="$1"
case "$arch:$(uname -m)" in
    arm64:arm64|x64:x86_64) ;;
    *) echo "Wrong Mac architecture for $arch" >&2; exit 1 ;;
esac

name="diff4xlsx-for-excel-macos-$arch"
bundle="build/$name"
mkdir -p "$bundle" dist
python addin/build.py "$bundle/diff4xlsx.xlam"
osacompile -o "$bundle/diff4xlsx.scpt" addin/mac/diff4xlsx.applescript
python -m PyInstaller --noconfirm --onefile --name compare --distpath "$bundle" src/diff4xlsx/excel.py
for script in addin/mac/*.command; do
    install -m 755 "$script" "$bundle/"
done
ditto -c -k --keepParent "$bundle" "dist/$name.zip"
