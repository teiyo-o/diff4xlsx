#!/bin/bash
set -eu
cd "$(dirname "$0")"

office="$HOME/Library/Group Containers/UBF8T346G9.Office"
startup="$office/User Content.localized/Startup.localized/Excel"
scripts="$HOME/Library/Application Scripts/com.microsoft.Excel"
support="$HOME/Library/Application Support/diff4xlsx"

if /usr/bin/pgrep -x 'Microsoft Excel' >/dev/null; then
    echo "Quit Excel completely and try again."
    exit 1
fi

if [ "${1:-}" = --uninstall ]; then
    rm -f "$startup/diff4xlsx.xlam" "$scripts/diff4xlsx.scpt" "$support/compare"
    rmdir "$support" 2>/dev/null || true
    echo "Removed the diff4xlsx Compare tab."
    exit 0
fi

if [ ! -d "$office" ]; then
    echo "Open Microsoft Excel once, quit it, then run this installer again."
    exit 1
fi

./compare --version
mkdir -p "$startup" "$scripts" "$support"
install -m 755 compare "$support/compare"
install -m 644 diff4xlsx.scpt "$scripts/diff4xlsx.scpt"
install -m 644 diff4xlsx.xlam "$startup/diff4xlsx.xlam"
echo "Open Excel and look for the Compare tab."
