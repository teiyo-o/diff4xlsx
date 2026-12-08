Option Explicit

Private WithEvents App As Application

Private Sub Workbook_Open()
    Set App = Application
End Sub

Private Sub App_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    On Error Resume Next
    showBoth Sh, Target
End Sub

' Don't leave a text about a comparison behind in another workbook
Private Sub App_WindowDeactivate(ByVal Wb As Workbook, ByVal Wn As Window)
    On Error Resume Next
    If Not changeList(Wb) Is Nothing Then
        Application.StatusBar = False
    End If
End Sub
