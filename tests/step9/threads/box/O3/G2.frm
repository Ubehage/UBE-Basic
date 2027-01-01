VERSION 5.00
Begin VB.Form G2
   Caption = "O3 second"
   ClientWidth = 3600
   ClientHeight = 900
   StartUpPosition = 0
   ClientLeft = 300
   ClientTop = 2400
   Begin VB.Timer tmr2
      Left = 100
      Top = 100
      Interval = 100
   End
End
Attribute VB_Name = "G2"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub tmr2_Timer()
    tmr2.Enabled = False
    G3.Show vbModal
End Sub
