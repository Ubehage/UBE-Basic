VERSION 5.00
Begin VB.Form FMain
   Caption = "P01 list"
   ClientWidth = 6000
   ClientHeight = 4800
   StartUpPosition = 2
   Begin VB.ListBox lstA
      Left = 120
      Top = 120
      Width = 2700
      Height = 3000
      TabIndex = 0
   End
   Begin VB.CommandButton cmdHit
      Left = 3000
      Top = 120
      Width = 1500
      Height = 450
      TabIndex = 1
      Caption = "Hit"
   End
   Begin VB.TextBox txtIn
      Left = 3000
      Top = 720
      Width = 2700
      Height = 330
      TabIndex = 2
      Text = ""
   End
   Begin VB.Label lblHit
      Left = 3000
      Top = 1200
      Width = 2700
      Height = 300
      TabIndex = 3
      Caption = "0"
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Public Hits As Long, Letters As Long
Private Sub cmdHit_Click()
    Hits = Hits + 1
    lblHit.Caption = Hits
    Check App.ThreadID = MainID, "click on the thread of Main"
End Sub
Private Sub txtIn_KeyPress(KeyAscii As Integer)
    Letters = Letters + 1
End Sub
