VERSION 5.00
Begin VB.Form Entry
   Caption = "Entry"
   ClientHeight = 3000
   Begin VB.TextBox Field
      Text = "Ready"
      BeginProperty Font
         Name = "Arial"
         Size = 12
      EndProperty
   End
   OleObjectBlob = "Entry.frx":0000
End
Attribute VB_Name = "Entry"
Option Explicit

Private Sub Field_Change()
    If Len(Field.Text) > 0 Then
        Debug.Print Field.Text
    End If
End Sub
