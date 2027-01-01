VERSION 5.00
Begin VB.Form FOne
   Caption = "P04 dialog of Main"
   ClientWidth = 4500
   ClientHeight = 1800
   StartUpPosition = 0
   ClientLeft = 3000
   ClientTop = 3000
   Begin VB.CommandButton cmdOne
      Left = 120
      Top = 600
      Width = 2000
      Height = 450
      TabIndex = 0
      Caption = "Close one"
   End
   Begin VB.Label lblOne
      Left = 120
      Top = 120
      Width = 4000
      Height = 300
      TabIndex = 1
      Caption = "-"
   End
End
Attribute VB_Name = "FOne"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub cmdOne_Click()
    Hide
End Sub
