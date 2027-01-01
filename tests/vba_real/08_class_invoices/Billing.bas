Attribute VB_Name = "Billing"
Option Explicit

' Group invoice lines into Invoice objects and write one row per invoice.
Sub Main()
    Dim src As Worksheet, dst As Worksheet
    Dim invoices As New Collection, inv As Invoice
    Dim r As Long, out As Long, key As String, problems As String

    Set src = Worksheets("Lines")
    Set dst = Worksheets("Invoices")
    For r = 2 To src.Cells(src.Rows.Count, 1).End(xlUp).Row
        key = src.Cells(r, 1).Value
        Set inv = Nothing
        On Error Resume Next
        Set inv = invoices(key)
        On Error GoTo 0
        If inv Is Nothing Then
            Set inv = New Invoice
            inv.Number = key
            inv.Customer = src.Cells(r, 2).Value
            If inv.Customer = "Export" Then inv.TaxRate = 0
            invoices.Add inv, key
        End If
        On Error GoTo BadLine
        inv.AddLine src.Cells(r, 3).Value, src.Cells(r, 4).Value
        On Error GoTo 0
NextLine:
    Next r

    dst.Range("A1:F1").Value = Array("Invoice", "Customer", "Lines", "Subtotal", "Tax", "Total")
    out = 2
    For Each inv In invoices
        dst.Cells(out, 1).Value = inv.Number
        dst.Cells(out, 2).Value = inv.Customer
        dst.Cells(out, 3).Value = inv.LineCount
        dst.Cells(out, 4).Value = inv.Subtotal
        dst.Cells(out, 5).Value = inv.Tax
        dst.Cells(out, 6).Value = inv.Total
        out = out + 1
    Next inv
    dst.Cells(out + 1, 1).Value = problems
    Exit Sub

BadLine:
    problems = problems & "Row " & r & ": " & Err.Description & " (" & (Err.Number - vbObjectError) & ")"
    Resume NextLine
End Sub
