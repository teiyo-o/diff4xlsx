#!/bin/bash
# Only for a fresh GitHub-hosted Mac. Exercise the installed AppleScript and binary.
set -eu
test "${GITHUB_ACTIONS:-}" = true
name="diff4xlsx-for-excel-macos-$1"
ditto -x -k "dist/$name.zip" build/check
bundle="build/check/$name"
office="$HOME/Library/Group Containers/UBF8T346G9.Office"
scripts="$HOME/Library/Application Scripts/com.microsoft.Excel"
startup="$office/User Content.localized/Startup.localized/Excel"
mkdir -p "$office"
test ! -e "$startup/diff4xlsx.xlam"
test ! -e "$scripts/diff4xlsx.scpt"
test ! -e "$HOME/Library/Application Support/diff4xlsx/compare"
"$bundle/Install.command"
trap '"$bundle/Uninstall.command"' EXIT
cmp "$bundle/diff4xlsx.xlam" "$startup/diff4xlsx.xlam"
osascript - "$scripts/diff4xlsx.scpt" "$PWD/samples" <<'APPLESCRIPT'
on run argv
    set bridge to load script (POSIX file (item 1 of argv))
    set sampleDir to item 2 of argv
    set workDir to bridge's makeFolder("")
    set oldPath to sampleDir & "/budget_old.xlsx"
    set newPath to sampleDir & "/budget_new.xlsx"
    set cloudDir to workDir & "/OneDrive-Test"
    do shell script "/bin/mkdir " & quoted form of cloudDir
    set cloudFile to cloudDir & "/O'Brien budget.xlsx"
    set retryText to bridge's compareFiles(cloudFile & linefeed & newPath & linefeed & workDir)
    if retryText does not start with "3:" then error retryText
    do shell script "/bin/cp " & quoted form of oldPath & " " & quoted form of cloudFile
    set replyText to bridge's compareFiles(cloudFile & linefeed & newPath & linefeed & workDir)
    do shell script "/bin/rm " & quoted form of cloudFile & " && /bin/rmdir " & quoted form of cloudDir
    if replyText does not start with "1:5 changes found" then error replyText
    do shell script "/usr/bin/unzip -tq " & quoted form of (workDir & "/compared.xlsx")
    do shell script "/bin/rm " & quoted form of (workDir & "/compared.xlsx") & " " & quoted form of (workDir & "/message.txt") & " && /bin/rmdir " & quoted form of workDir
end run
APPLESCRIPT
