VERSION 5.00
Begin VB.Form FMain
   Caption = "M6 clicks"
   ClientWidth = 4500
   ClientHeight = 1500
   StartUpPosition = 0
   ClientLeft = 300
   ClientTop = 600
   Begin VB.CommandButton cmdA
      Left = 120
      Top = 120
      Width = 1500
      Height = 450
      TabIndex = 0
      Caption = "Hit"
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Public Downs As Long, Ups As Long, Clicks As Long
Private Sub cmdA_Click()
    Clicks = Clicks + 1
End Sub
Private Sub cmdA_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Downs = Downs + 1
End Sub
Private Sub cmdA_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Ups = Ups + 1
End Sub
