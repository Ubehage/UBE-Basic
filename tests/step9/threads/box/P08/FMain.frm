VERSION 5.00
Begin VB.Form FMain
   Caption = "P08 control array"
   ClientWidth = 9000
   ClientHeight = 6600
   StartUpPosition = 2
   Begin VB.Label lblA
      Left = 60
      Top = 60
      Width = 600
      Height = 240
      TabIndex = 0
      Index = 0
      Caption = "base"
   End
   Begin VB.CommandButton cmdA
      Left = 7800
      Top = 120
      Width = 900
      Height = 300
      TabIndex = 1
      Index = 0
      Caption = "0"
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Public Clicks As Long
Private Sub cmdA_Click(Index As Integer)
    Clicks = Clicks + Index: Note ":: click of " & Index
End Sub
