VERSION 5.00
Begin VB.Form FSub
   Caption = "sub"
   ClientWidth = 3000
   ClientHeight = 1500
   StartUpPosition = 0
   ClientLeft = 6000
   ClientTop = 600
   Begin VB.TextBox txtA
      Left = 120
      Top = 120
      Width = 2700
      Height = 330
      TabIndex = 0
      Text = ""
   End
   Begin VB.ListBox lstA
      Left = 120
      Top = 500
      Width = 2700
      Height = 900
      TabIndex = 1
   End
End
Attribute VB_Name = "FSub"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub txtA_Change()
    lstA.AddItem txtA.Text
    If lstA.ListCount > 20 Then lstA.Clear
End Sub
Private Sub Form_Activate()
    AtomicAdd Taken, 1
End Sub
Private Sub Form_Resize()
    If WindowState <> vbMinimized Then txtA.Width = ScaleWidth
End Sub
