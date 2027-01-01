VERSION 5.00
Begin VB.Form FMain
   Caption = "P07b error in an event"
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
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub txtA_Change()
    Err.Raise 1234, , "mine, not handled"
End Sub
