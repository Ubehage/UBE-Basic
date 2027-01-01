VERSION 5.00
Begin VB.Form FMain
   Caption = "P05 closed under use"
   ClientWidth = 4500
   ClientHeight = 2400
   StartUpPosition = 2
   Begin VB.Label lblA
      Left = 120
      Top = 120
      Width = 4000
      Height = 300
      TabIndex = 0
      Caption = "-"
   End
   Begin VB.TextBox txtA
      Left = 120
      Top = 480
      Width = 4000
      Height = 330
      TabIndex = 1
      Text = ""
   End
   Begin VB.ListBox lstA
      Left = 120
      Top = 900
      Width = 4000
      Height = 1200
      TabIndex = 2
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub Form_Load()
    AtomicAdd Loads, 1
End Sub
Private Sub Form_Unload(Cancel As Integer)
    AtomicAdd Unloads, 1
End Sub
Private Sub txtA_Change()
    AtomicAdd Changes, 1
End Sub
