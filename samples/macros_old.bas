Attribute VB_Name = "Invoices"
Option Explicit

Const TaxRate = 0.19

' Adds tax to every amount in column B
Sub AddTax()
    Dim row As Long
    For row = 2 To 50
        Cells(row, 3).Value = Cells(row, 2).Value * (1 + TaxRate)
    Next row
End Sub

Sub ClearSheet()
    Range("A2:C50").ClearContents
End Sub

Function IsOverdue(dueDate As Date) As Boolean
    IsOverdue = dueDate < Date
End Function
