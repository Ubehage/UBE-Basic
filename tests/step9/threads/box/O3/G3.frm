VERSION 5.00
Begin VB.Form G3
   Caption = "O3 third"
   ClientWidth = 3600
   ClientHeight = 900
   StartUpPosition = 0
   ClientLeft = 300
   ClientTop = 4500
   Begin VB.Timer tmr3
      Left = 100
      Top = 100
      Interval = 600
   End
End
Attribute VB_Name = "G3"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub tmr3_Timer()
    tmr3.Enabled = False
    Unload G2
    Unload Me
End Sub
