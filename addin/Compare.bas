Attribute VB_Name = "Compare"
Option Explicit

' The buttons on Excel's Compare tab. The comparing itself is done by diff4xlsx, which gets
' a copy of the open workbook and makes a new one with both versions side by side.
' The user's own workbook is never edited.

Private Const TITLE As String = "Compare"
Private Const LIST_NAME As String = "diff4xlsx_changes"
Private Const CORNER_NAME As String = "diff4xlsx_corner"
Private Const SMALLEST_ZOOM As Long = 70
#If Mac Then
Private Const MAC_SCRIPT As String = "diff4xlsx.scpt"
#End If
Private position As Long
Private last_book As String
Private ribbon As Object

Public Sub ribbonLoaded(loaded As Object)
    Set ribbon = loaded
End Sub

' A new window opens on the Home tab, but the buttons for walking through are on this one
Private Sub showTab()
    On Error Resume Next
    ribbon.ActivateTab "diff4xlsx"
End Sub

Public Sub showLinkButton(control As Object, ByRef visible)
#If Mac Then
    visible = True
#Else
    visible = False
#End If
End Sub

Public Sub compareWithOlder(control As Object)
    Dim book As Workbook, older As String, message As String

    On Error GoTo Failed
    Set book = openBook()
    If book Is Nothing Then
        Exit Sub
    End If
#If Mac Then
    If control.Id = "diff4xlsxLink" Then
        older = Trim$(AppleScriptTask(MAC_SCRIPT, "pickLink", book.Name))
        If older <> "" And Not isOfficeLink(older) Then
            MsgBox "Enter an HTTPS workbook link from OneDrive or SharePoint.", vbInformation, TITLE
            Exit Sub
        End If
    Else
        older = pickOlder(book)
    End If
#Else
    older = pickOlder(book)
#End If
    If older = "" Then
        Exit Sub
    End If
    message = runCompare(book, older)
    If Left$(message, 1) = "!" Then
        MsgBox Mid$(message, 2), vbInformation, TITLE
    Else
        Application.StatusBar = message
    End If
    Exit Sub
Failed:
    message = Err.Description
    tidy
    MsgBox "The comparison didn't work: " & message, vbExclamation, TITLE
End Sub

Public Sub nextChange(control As Object)
    goToChange 1
End Sub

Public Sub previousChange(control As Object)
    goToChange -1
End Sub

Public Sub toggleUnchanged(control As Object)
    Dim list As Range
    On Error GoTo Failed
    Set list = currentList()
    If Not list Is Nothing Then
        hideUnchanged list.Worksheet.Parent
    End If
    Exit Sub
Failed:
    tidy
    MsgBox "The rows can't be hidden: " & Err.Description, vbExclamation, TITLE
End Sub

Public Sub showList(control As Object)
    Dim list As Range
    Set list = currentList()
    If Not list Is Nothing Then
        Application.Goto list.Worksheet.Range("A1"), True
    End If
End Sub

' Returns what to tell the user. It starts with "!" if there is no comparison to look at.
Public Function runCompare(book As Workbook, older As String, Optional engine As String) As String
    Dim shell As Object, files As Object, list As Range
    Dim folder As String, current As String, before As String, message As String
    Dim copied As String, extension As String
    Dim code As Long

#If Mac Then
    Dim reply As String
    On Error GoTo Failed
    Application.Cursor = xlWait
    Application.StatusBar = "Comparing..."
    folder = AppleScriptTask(MAC_SCRIPT, "makeFolder", "")
    If Left$(folder, 1) <> "/" Then
        Err.Raise 5, TITLE, "Could not create a temporary folder."
    End If

    current = book.Name
    If InStr(current, ".") = 0 Then
        current = current & ".xlsx"
    End If
    If InStr(current, "*") Or InStr(current, "?") Or InStr(current, "/") Then
        Err.Raise 5, TITLE, "Save the workbook with a different name first."
    End If
    MkDir folder & "/new"
    current = folder & "/new/" & current
    Application.EnableEvents = False
    book.SaveCopyAs current
    Application.EnableEvents = True
    If isOfficeLink(older) Then
        reply = "3:"
    Else
        reply = AppleScriptTask(MAC_SCRIPT, "compareFiles", older & vbLf & current & vbLf & folder)
    End If
    If Left$(reply, 2) = "3:" Then
        Application.StatusBar = "Opening the older version through Excel..."
        MkDir folder & "/old"
        saveCloudCopy book, older, folder, copied
        reply = AppleScriptTask(MAC_SCRIPT, "compareFiles", copied & vbLf & current & vbLf & folder)
    End If
    If Mid$(reply, 2, 1) <> ":" Then
        Err.Raise 5, TITLE, "No reply from the comparison helper. Reinstall the Mac add-in."
    End If
    code = CInt(Left$(reply, 1))
    message = Mid$(reply, 3)
#Else
    Set shell = CreateObject("WScript.Shell")
    Set files = CreateObject("Scripting.FileSystemObject")
    If engine = "" Then
        engine = shell.ExpandEnvironmentStrings("%LOCALAPPDATA%\diff4xlsx\diff4xlsx.exe")
    End If
    If Not files.FileExists(engine) Then
        runCompare = "!A part of diff4xlsx is missing. Install it again."
        Exit Function
    End If

    On Error GoTo Failed
    Application.Cursor = xlWait
    Application.StatusBar = "Comparing..."
    folder = files.BuildPath(files.GetSpecialFolder(2).Path, files.GetTempName())
    files.CreateFolder folder
    current = book.Name
    If InStr(current, ".") = 0 Then
        current = current & ".xlsx"
    End If
    current = files.BuildPath(folder, current)
    saveCopy files, book, current
    before = older
    If LCase$(Left$(older, 4)) = "http" Then
        before = syncedPath(shell, files, older)
    End If
    extension = LCase$(files.GetExtensionName(older))
    If before = "" Or extension = "xls" Or extension = "xlsb" Then
        files.CreateFolder files.BuildPath(folder, "older")
        copied = files.BuildPath(files.BuildPath(folder, "older"), Mid$(older, InStrRev(Replace(older, "\", "/"), "/") + 1))
        If before = "" Then
            download older, copied
        Else
            files.CopyFile before, copied
        End If
        If extension = "xls" Or extension = "xlsb" Then
            modernize files, copied
        End If
        before = copied
        book.Activate
    End If

    code = shell.Run(quoted(engine) & " --from-excel " & quoted(before) & " " & quoted(current) & " " & quoted(folder), 0, True)
    message = readText(files, files.BuildPath(folder, "message.txt"))
#End If
    If code = 0 Then
        runCompare = "!No differences found."
    ElseIf code <> 1 Then
        runCompare = "!" & message
    Else
        showComparison files, folder, book.Name
        position = 0
        runCompare = message
        Set list = changeList(ActiveWorkbook)
        If Not list Is Nothing Then
            runCompare = message & "  " & showChange(list, 1)
        End If
    End If
    tidy
    removeFolder files, folder, current, copied
    Exit Function

Failed:
    code = Err.Number
    message = Err.Description
    tidy
    If folder <> "" Then
        removeFolder files, folder, current, copied
    End If
    Err.Raise code, TITLE, message
End Function

#If Mac Then
Private Function isOfficeLink(address As String) As Boolean
    Dim host As String
    If Len(address) <= 8 Or LCase$(Left$(address, 8)) <> "https://" Then
        Exit Function
    End If
    If InStr(address, vbCr) Or InStr(address, vbLf) Or InStr(address, "\") Then
        Exit Function
    End If

    host = LCase$(Split(Mid$(address, 9), "/")(0))
    If host = "" Or host Like "*[!a-z0-9.-]*" Then
        Exit Function
    End If

    isOfficeLink = host = "1drv.ms" Or host = "onedrive.live.com" Or _
        host = "d.docs.live.net" Or host Like "*.sharepoint.com"
End Function

' Use Excel's existing sign-in. Never close a workbook the user had open.
Private Sub saveCloudCopy(book As Workbook, address As String, folder As String, ByRef copied As String)
    Dim opened As Workbook, existing As Workbook, books As New Collection
    Dim security As Long, events As Boolean, owned As Boolean, failed As Boolean

    security = Application.AutomationSecurity
    events = Application.EnableEvents
    On Error GoTo FailedOpen
    For Each existing In Workbooks
        books.Add existing
        If existing.FullName = address Then
            Set opened = existing
        End If
    Next existing

    Application.EnableEvents = False
    Application.AutomationSecurity = 3
    If opened Is Nothing Then
        Set opened = Workbooks.Open(Filename:=address, UpdateLinks:=0, ReadOnly:=True, _
            IgnoreReadOnlyRecommended:=True, AddToMru:=False)
        If opened Is Nothing Then
            GoTo FailedOpen
        End If
        For Each existing In books
            If existing Is opened Then
                GoTo HaveBook
            End If
        Next existing
        owned = True
    End If

HaveBook:
    If opened Is book Then
        GoTo FailedOpen
    End If
    If InStr(opened.Name, "*") Or InStr(opened.Name, "?") Or InStr(opened.Name, "/") Then
        GoTo FailedOpen
    End If
    copied = folder & "/old/" & opened.Name
    opened.SaveCopyAs copied
    GoTo Finish

FailedOpen:
    failed = True
Finish:
    On Error Resume Next
    If owned Then
        opened.Close SaveChanges:=False
    End If
    Application.AutomationSecurity = security
    book.Activate
    Application.EnableEvents = events
    On Error GoTo 0
    If failed Then
        Err.Raise 5, TITLE, "Excel could not copy the older workbook. Check your OneDrive sign-in and access, or download the file and choose it locally."
    End If
End Sub
#End If

' For files in OneDrive, Excel gives a web address, even if they are on this computer as well.
' Returns where that is, or "" if this isn't in the user's own OneDrive.
#If Not Mac Then
Private Function syncedPath(shell As Object, files As Object, address As String) As String
    Const ACCOUNTS As String = "HKCU\Software\Microsoft\OneDrive\Accounts\"
    Dim start As String, path As String

    start = setting(shell, ACCOUNTS & "Personal\cid")
    If start <> "" Then
        path = pathBelow(address, "https://d.docs.live.net/" & start & "/", setting(shell, ACCOUNTS & "Personal\UserFolder"))
    End If
    If path = "" Then
        start = setting(shell, ACCOUNTS & "Business1\ServiceEndpointUri") ' .../personal/name/_api
        If LCase$(Right$(start, 5)) = "/_api" Then
            path = pathBelow(address, Left$(start, Len(start) - 4) & "Documents/", setting(shell, ACCOUNTS & "Business1\UserFolder"))
        End If
    End If
    If path = "" Then
        Exit Function
    End If
    If Not files.FileExists(path) Then
        path = Replace(path, "%20", " ")
    End If
    If files.FileExists(path) Then
        syncedPath = path
    End If
End Function

Private Function pathBelow(address As String, start As String, folder As String) As String
    If folder = "" Or LCase$(Left$(address, Len(start))) <> LCase$(start) Then
        Exit Function
    End If
    pathBelow = folder & "\" & Replace(Mid$(address, Len(start) + 1), "/", "\")
End Function

Private Function setting(shell As Object, name As String) As String
    On Error Resume Next ' there may be no such account
    setting = shell.RegRead(name)
End Function

' Everything else on the web, such as a team's SharePoint: Excel can open it with the user's account
Private Sub download(address As String, path As String)
    Dim book As Workbook, opened As Workbook, security As Long, code As Long, problem As String

    For Each book In Workbooks ' not "opened": that one gets closed below
        If LCase$(book.FullName) = LCase$(address) Then
            book.SaveCopyAs path
            Exit Sub
        End If
    Next book
    security = Application.AutomationSecurity
    Application.AutomationSecurity = 3 ' its macros must not run
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False ' one message is enough if it can't be opened
    On Error GoTo Finish
    Set opened = Workbooks.Open(address, 0, True, AddToMru:=False)
    opened.SaveCopyAs path
Finish:
    code = Err.Number
    problem = Err.Description
    If Not opened Is Nothing Then
        closeQuietly opened
    End If
    Application.AutomationSecurity = security
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    If code <> 0 Then
        Err.Raise code, TITLE, problem
    End If
End Sub

' A copy, so that edits which aren't saved yet are compared too
Private Sub saveCopy(files As Object, book As Workbook, path As String)
    Dim copied As Workbook
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Select Case book.FileFormat
        Case 6, 19, 20, 21, 22, 23, 24, 36, 42, 62, -4158 ' CSV and other text
            ' As text, Excel would write 2019-03-04 as 3/4/2019. A workbook keeps the real values.
            book.Worksheets(1).Copy
            Set copied = ActiveWorkbook
            copied.SaveAs path & ".xlsx", xlOpenXMLWorkbook
            copied.Close False
            files.MoveFile path & ".xlsx", path
        Case 50, 51, 52, 53, 54, 60 ' .xlsx, .xlsm, templates, .xlsb and .ods
            book.SaveCopyAs path
            If book.FileFormat = 50 Then
                modernize files, path
            End If
        Case Else ' .xls and the like
            book.SaveCopyAs path
            modernize files, path
    End Select
    book.Activate
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.EnableEvents = True
End Sub

' diff4xlsx can't read the formulas in .xls and .xlsb files, but Excel can. This turns such a
' copy into a modern workbook and keeps its name.
Private Sub modernize(files As Object, path As String)
    Dim opened As Workbook, security As Long, temporary As String, suffix As String

    temporary = files.BuildPath(files.GetParentFolderName(path), files.GetBaseName(files.GetTempName()))
    suffix = "." & files.GetExtensionName(path)
    files.MoveFile path, temporary & suffix ' two open workbooks can't have the same name
    security = Application.AutomationSecurity
    Application.AutomationSecurity = 3 ' its macros must not run
    On Error GoTo Finish
    Set opened = Workbooks.Open(temporary & suffix, 0, True, AddToMru:=False)
    If opened.HasVBProject Then
        opened.SaveAs temporary & "-new", xlOpenXMLWorkbookMacroEnabled
    Else
        opened.SaveAs temporary & "-new", xlOpenXMLWorkbook
    End If
    suffix = opened.FullName
    opened.Close False
    files.MoveFile suffix, path
Finish:
    Application.AutomationSecurity = security
    If Not files.FileExists(path) Then ' let diff4xlsx try the original
        If Not opened Is Nothing Then
            closeQuietly opened
        End If
        files.MoveFile temporary & "." & files.GetExtensionName(path), path
    End If
End Sub

Private Sub closeQuietly(book As Workbook)
    On Error Resume Next
    book.Close False
End Sub

#End If

' Opened as a new workbook: it can be saved anywhere, or just closed.
Private Sub showComparison(files As Object, folder As String, book_name As String)
    Dim compared As Workbook, sheet As Worksheet, first As Object, path As String

#If Mac Then
    path = folder & "/compared.xlsx"
#Else
    path = files.BuildPath(folder, files.GetBaseName(book_name) & " - compared.xlsx")
    files.MoveFile files.BuildPath(folder, "compared.xlsx"), path
#End If
    Set compared = Workbooks.Add(path)
#If Not Mac Then
    compared.Windows(1).WindowState = xlMaximized ' two versions need the room
#End If
    Set first = compared.ActiveSheet
    For Each sheet In compared.Worksheets
        If Not corner(sheet) Is Nothing Then
            sheet.Activate
            fitWindow corner(sheet)
        End If
    Next sheet
    first.Activate
    showTab
    compared.Saved = True
End Sub

' Both versions next to each other if they fit. If not, each gets half of the window: the halves
' go up and down together, and each has its own scroll bar for going sideways.
Private Sub fitWindow(corner As Range)
    Dim zoom As Long
    With ActiveWindow
        .FreezePanes = False
        .Split = False
        .ScrollRow = 1
        .ScrollColumn = 1
        .DisplayOutline = False
        zoom = Int(100 * (.UsableWidth - 24) / (2 * corner.Left))
        If zoom >= SMALLEST_ZOOM Then
            .Zoom = IIf(zoom > 100, 100, zoom)
            .SplitColumn = 0
            .SplitRow = corner.Row - 1
            .FreezePanes = True
        Else
            .Zoom = 100
            .SplitRow = corner.Row - 1
            .SplitHorizontal = .UsableWidth / 2
            .Panes(.Panes.Count).ScrollColumn = corner.Column
            .ScrollColumn = 1
        End If
    End With
End Sub

' The first cell of the new version below the header, or nothing if this isn't a comparison
Private Function corner(sheet As Object) As Range
    On Error Resume Next
    Set corner = sheet.Names(CORNER_NAME).RefersToRange
End Function

Public Sub hideUnchanged(book As Workbook)
    Dim sheet As Worksheet, before As Object, first As Range, hide As Boolean

    Set first = firstUnchanged(book)
    If first Is Nothing Then
        MsgBox "There is nothing to hide: every row here has a change.", vbInformation, TITLE
        Exit Sub
    End If
    hide = Not first.Hidden
    Set before = book.ActiveSheet
    Application.ScreenUpdating = False
    For Each sheet In book.Worksheets
        If Not corner(sheet) Is Nothing Then
            sheet.Outline.ShowLevels RowLevels:=IIf(hide, 1, 2)
        End If
    Next sheet
    before.Activate
    If Not corner(before) Is Nothing Then ' otherwise the rows that are left can be out of view
        With ActiveWindow.Panes(ActiveWindow.Panes.Count)
            .ScrollRow = IIf(hide Or ActiveCell.Row - 8 < corner(before).Row, corner(before).Row, ActiveCell.Row - 8)
        End With
    End If
    Application.ScreenUpdating = True
End Sub

Private Function firstUnchanged(book As Workbook) As Range
    Dim sheet As Worksheet, row As Long
    For Each sheet In book.Worksheets
        If Not corner(sheet) Is Nothing Then
            For row = 1 To sheet.UsedRange.Rows.Count
                If sheet.Rows(row).OutlineLevel > 1 Then
                    Set firstUnchanged = sheet.Rows(row)
                    Exit Function
                End If
            Next row
        End If
    Next sheet
End Function

Private Sub goToChange(direction As Long)
    Dim list As Range
    On Error GoTo Failed
    Set list = currentList()
    If Not list Is Nothing Then
        Application.StatusBar = showChange(list, direction)
    End If
    Exit Sub
Failed:
    tidy
    MsgBox "This change can't be shown: " & Err.Description, vbExclamation, TITLE
End Sub

Public Function showChange(list As Range, direction As Long) As String
    Dim line As Range, link As Hyperlink
    If last_book <> ActiveWorkbook.Name Then
        position = 0
    End If
    last_book = ActiveWorkbook.Name
    position = position + direction
    If position > list.Rows.Count Then
        position = 1
    End If
    If position < 1 Then
        position = list.Rows.Count
    End If

    Set line = list.Rows(position)
    showChange = "Change " & position & " of " & list.Rows.Count
    If line.Hyperlinks.Count > 0 Then
        Set link = line.Hyperlinks(1)
        showChange = showChange & ":  " & link.ScreenTip
        showSpot Application.Range(link.SubAddress)
    Else
        Application.Goto line
    End If
End Function

' Selects a cell in both versions and brings both into view
Private Sub showSpot(target As Range)
    Dim right As Range, bottom As Pane, size As Long, col As Long
    target.Worksheet.Activate
    Set right = corner(target.Worksheet)
    If right Is Nothing Or target.Address = "$A$1" Then
        target.Select
        Exit Sub
    End If
    size = right.Column - 1 ' columns on each side
    ActiveWindow.Panes(ActiveWindow.Panes.Count).Activate
    If target.Column > size Then
        Union(target, target.Offset(0, -size)).Select
        col = target.Column - size
    Else
        Union(target, target.Offset(0, size)).Select
        col = target.Column
    End If
    target.Cells(1, 1).Activate
    With ActiveWindow
        Set bottom = .Panes(.Panes.Count)
        If target.Row >= right.Row Then
            If Intersect(bottom.VisibleRange.EntireRow, target.Cells(1, 1)) Is Nothing Or _
               target.Row > bottom.ScrollRow + bottom.VisibleRange.Rows.Count - 3 Then
                bottom.ScrollRow = IIf(target.Row - 8 > right.Row, target.Row - 8, right.Row)
            End If
        End If
        If .Panes.Count = 4 Then
            If col <= 3 Then
                col = 1
            Else
                col = col - 2
            End If
            .ScrollRow = 1 ' without a pane, this is about the top ones and ScrollColumn about the left ones
            .ScrollColumn = col
            Do While col > 1 ' near the end, the new version would come into view on the left too
                If .Panes(1).VisibleRange.Column + .Panes(1).VisibleRange.Columns.Count - 1 <= size + 1 Then
                    Exit Do
                End If
                col = col - 1
                .ScrollColumn = col
            Loop
            bottom.ScrollColumn = col + size
        End If
    End With
End Sub

' The status bar shows both versions of the selected cell in full
Public Sub showBoth(sheet As Object, target As Range)
    Dim right As Range, size As Long, col As Long, before As String, after As String
    If changeList(sheet.Parent) Is Nothing Then
        Exit Sub
    End If
    Set right = corner(sheet)
    If right Is Nothing Then
        Exit Sub
    End If
    size = right.Column - 1
    col = target.Column
    If col > size Then
        col = col - size
    End If
    If target.Row < 3 Or col < 2 Or col > size Then
        Application.StatusBar = False
        Exit Sub
    End If
    before = sheet.Cells(target.Row, col).Text
    after = sheet.Cells(target.Row, col + size).Text
    If before = after Then
        Application.StatusBar = False
    Else
        Application.StatusBar = "Old:  " & IIf(before = "", "(empty)", before) & "     New:  " & IIf(after = "", "(empty)", after)
    End If
End Sub

Private Function currentList() As Range
    If Not ActiveWorkbook Is Nothing Then
        Set currentList = changeList(ActiveWorkbook)
    End If
    If currentList Is Nothing Then
        MsgBox "This works in a comparison. Click Compare with older version first.", vbInformation, TITLE
    End If
End Function

Public Function changeList(book As Workbook) As Range
    On Error Resume Next
    Set changeList = book.Names(LIST_NAME).RefersToRange
End Function

Private Function openBook() As Workbook
    Set openBook = ActiveWorkbook
    If openBook Is Nothing Then
        MsgBox "Open the newer version first. If Excel shows it in Protected View, click Enable Editing.", vbInformation, TITLE
    ElseIf Not changeList(openBook) Is Nothing Then
        MsgBox "This is already a comparison. Switch to the workbook you want to compare.", vbInformation, TITLE
        Set openBook = Nothing
    End If
End Function

Private Function pickOlder(book As Workbook) As String
#If Mac Then
    pickOlder = AppleScriptTask(MAC_SCRIPT, "pickOlder", book.Name)
#Else
    With Application.FileDialog(3) ' a file picker
        .TITLE = "Choose the older version of " & book.Name
        .ButtonName = "Compare"
        .AllowMultiSelect = False
        If book.path <> "" Then
            .InitialFileName = book.path & Application.PathSeparator
        End If
        .Filters.Clear
        .Filters.Add "Spreadsheets", "*.xlsx;*.xlsm;*.xls;*.xlsb;*.xltx;*.xltm;*.ods;*.csv;*.tsv;*.txt;*.xml"
        .Filters.Add "All files", "*.*"
        If .Show = -1 Then
            pickOlder = .SelectedItems(1)
        End If
    End With
#End If
End Function

#If Not Mac Then
Private Function readText(files As Object, path As String) As String
    readText = "diff4xlsx stopped without saying why."
    If files.FileExists(path) Then
        With files.OpenTextFile(path, 1, False, -1) ' as Unicode
            If Not .AtEndOfStream Then
                readText = .ReadAll
            End If
            .Close
        End With
    End If
End Function

Private Function quoted(text As String) As String
    quoted = """" & text & """"
End Function

#End If

Private Sub removeFolder(files As Object, folder As String, current As String, copied As String)
    On Error Resume Next
#If Mac Then
    If Left$(folder, 1) <> "/" Then
        Exit Sub
    End If
    If Left$(current, Len(folder) + 5) = folder & "/new/" Then
        Kill current
    End If
    RmDir folder & "/new"
    If Left$(copied, Len(folder) + 5) = folder & "/old/" Then
        Kill copied
    End If
    RmDir folder & "/old"
    Kill folder & "/message.txt"
    Kill folder & "/compared.xlsx"
    RmDir folder
#Else
    files.DeleteFolder folder, True
#End If
End Sub

Private Sub tidy()
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.Cursor = xlDefault
    Application.StatusBar = False
End Sub
