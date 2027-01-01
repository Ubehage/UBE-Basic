VERSION 5.00
Begin VB.Form FWork
   Caption = "work"
   ClientWidth = 3300
   ClientHeight = 1500
   StartUpPosition = 0
   Begin VB.Label lblNo
      Left = 120
      Top = 120
      Width = 2700
      Height = 300
      TabIndex = 0
      Caption = ""
   End
   Begin VB.TextBox txtNo
      Left = 120
      Top = 480
      Width = 2700
      Height = 330
      TabIndex = 1
      Text = ""
   End
   Begin VB.CheckBox chkNo
      Left = 120
      Top = 900
      Width = 2700
      Height = 300
      TabIndex = 2
      Caption = "done"
   End
End
Attribute VB_Name = "FWork"
Attribute VB_PredeclaredId = True
Option Explicit
Public Loads As Long, Changes As Long, Want As Long
Private Sub Form_Load()
    Loads = Loads + 1
    CheckIs App.ThreadID, Want, "Form_Load on the thread that loads it"
End Sub
Private Sub txtNo_Change()
    Changes = Changes + 1: If App.ThreadID <> Want Then Check False, "Change on another thread"
End Sub
