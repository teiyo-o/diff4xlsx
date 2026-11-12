Attribute VB_Name = "Invoices"
Option Explicit

Const TaxRate = 0.21

' Adds tax to every amount in column B
Sub AddTax()
    Dim Row As Long
    For Row = 2 To 500
        Cells(Row, 3).Value = Cells(Row, 2).Value * (1 + TaxRate)
    Next Row
End Sub

Function IsOverdue(dueDate As Date) As Boolean
    IsOverdue = dueDate < Date
End Function

' Asks before anything is printed
Sub PrintInvoices()
    If MsgBox("Print all invoices?", vbYesNo) = vbYes Then
        ActiveSheet.PrintOut
    End If
End Sub

Sub Auto_Open()
    AddTax
End Sub
