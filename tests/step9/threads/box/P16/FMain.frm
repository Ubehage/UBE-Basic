VERSION 5.00
Begin VB.Form FMain
   Caption = "P16 DoEvents"
   ClientWidth = 4500
   ClientHeight = 2400
   StartUpPosition = 2
   Begin VB.TextBox txtA
      Left = 120
      Top = 120
      Width = 4000
      Height = 330
      TabIndex = 0
      Text = ""
   End
   Begin VB.Label lblA
      Left = 120
      Top = 600
      Width = 4000
      Height = 300
      TabIndex = 1
      Caption = "-"
   End
   Begin VB.Timer tmrA
      Left = 0
      Top = 0
      Interval = 30
   End
   Begin VB.TextBox txtB
      Left = 120
      Top = 1100
      Width = 4000
      Height = 330
      TabIndex = 2
      Text = ""
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub txtA_Change()
    DoEvents
    lblA.Caption = Len(txtA.Text)
End Sub
Private Sub txtB_Change()
    DoEvents: DoEvents
End Sub
Private Sub tmrA_Timer()
    Dim i As Long
    AtomicAdd Ticks, 1
    For i = 1 To 5: DoEvents: Next i
End Sub
