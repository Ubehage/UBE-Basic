VERSION 5.00
Begin VB.Form FMain
   Caption = "P18 speed"
   ClientWidth = 4500
   ClientHeight = 1800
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
      Top = 600
      Width = 4000
      Height = 330
      TabIndex = 1
      Text = ""
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
