VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} EntryForm 
   Caption         =   "New ""order"""
   ClientHeight    =   3600
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   4800
   OleObjectBlob   =   "EntryForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "EntryForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    cboRegion.AddItem "North"
    cboRegion.AddItem "South"
    cboRegion.AddItem "East"
    txtName.Text = ""
End Sub

Private Sub cmdOK_Click()
    Dim ws As Worksheet, r As Long
    If Len(Trim$(txtName.Text)) = 0 Then
        MsgBox "Please enter a name.", vbExclamation
        txtName.SetFocus
        Exit Sub
    End If
    If cboRegion.ListIndex < 0 Then
        MsgBox "Please pick a region.", vbExclamation
        Exit Sub
    End If
    Set ws = Worksheets("Entries")
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    ws.Cells(r, 1).Value = Trim$(txtName.Text)
    ws.Cells(r, 2).Value = cboRegion.Value
    ws.Cells(r, 3).Value = chkRush.Value
    ws.Cells(r, 4).Value = IIf(optAir.Value, "Air", "Sea")
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Worksheets("Entries").Range("F1").Value = "Closed by user"
End Sub
