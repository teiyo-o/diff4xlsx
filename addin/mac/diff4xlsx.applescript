-- Called by AppleScriptTask from Excel. Pass paths as data, never as shell code.
on pickOlder(bookName)
    try
        return POSIX path of (choose file with prompt ("Choose the older version of " & bookName))
    on error number -128
        return ""
    end try
end pickOlder

on makeFolder(unused)
    -- Both sandboxed Excel and the helper can read the Office group container.
    set tempRoot to (POSIX path of (path to home folder)) & "Library/Group Containers/UBF8T346G9.Office"
    return do shell script "/usr/bin/mktemp -d " & quoted form of (tempRoot & "/diff4xlsx.XXXXXXXX")
end makeFolder

on compareFiles(requestText)
    set fields to paragraphs of requestText
    if (count of fields) is not 3 then error "File names cannot contain line breaks."
    set helperPath to (POSIX path of (path to home folder)) & "Library/Application Support/diff4xlsx/compare"
    set cmd to quoted form of helperPath & " --from-mac"
    repeat with filePath in fields
        set cmd to cmd & " " & quoted form of (contents of filePath)
    end repeat
    return do shell script cmd
end compareFiles
