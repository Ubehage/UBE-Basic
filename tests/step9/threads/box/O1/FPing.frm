VERSION 5.00
Begin VB.Form FPing
   Caption = "ping"
   ClientWidth = 2400
   ClientHeight = 900
   StartUpPosition = 0
   Begin VB.TextBox txtP
      Left = 120
      Top = 120
      Width = 2100
      Height = 330
      TabIndex = 0
      Text = ""
   End
End
Attribute VB_Name = "FPing"
Attribute VB_PredeclaredId = True
Option Explicit
Public Hits As Long, Owner1 As Long, Wrong As Long
Private Sub Form_Load()
    Owner1 = App.ThreadID
End Sub
Private Sub txtP_Change()
    Hits = Hits + 1
    If App.ThreadID <> Owner1 Then Wrong = Wrong + 1
End Sub
