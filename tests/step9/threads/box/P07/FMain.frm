VERSION 5.00
Begin VB.Form FMain
   Caption = "P07 errors"
   ClientWidth = 4500
   ClientHeight = 1800
   StartUpPosition = 2
   Begin VB.TextBox txtA
      Left = 120
      Top = 120
      Width = 4000
      Height = 330
      TabIndex = 0
      Text = ""
   End
   Begin VB.VScrollBar vscA
      Left = 4200
      Top = 120
      Width = 250
      Height = 1200
      TabIndex = 1
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Public Caught As Long
Private Sub txtA_Change()
    On Error GoTo Bad
    If txtA.Text = "bad" Then Err.Raise 1234, , "mine"
    Exit Sub
Bad:
    Caught = Err.Number
End Sub
Public Sub Fail(ByVal N As Long)
    Err.Raise N, "FMain", "own error " & N
End Sub
Public Property Get Oops() As Long
    Oops = 1 \ (Len(txtA.Text) * 0)
End Property
