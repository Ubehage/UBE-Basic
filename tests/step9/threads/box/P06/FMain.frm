VERSION 5.00
Begin VB.Form FMain
   Caption = "P06 timers"
   ClientWidth = 4500
   ClientHeight = 1800
   StartUpPosition = 2
   Begin VB.Timer tmrA
      Left = 0
      Top = 0
      Interval = 50
   End
   Begin VB.Timer tmrB
      Left = 0
      Top = 0
      Interval = 100
   End
   Begin VB.Timer tmrC
      Left = 0
      Top = 0
      Interval = 200
   End
   Begin VB.Label lblA
      Left = 120
      Top = 120
      Width = 4000
      Height = 300
      TabIndex = 0
      Caption = "-"
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit

Private Busy As Long
Private Sub tmrA_Timer()
    Busy = Busy + 1: Check Busy = 1, "timer procedures overlap"
    AtomicAdd A, 1: lblA.Caption = A & " " & B & " " & C
    Busy = Busy - 1
End Sub
Private Sub tmrB_Timer()
    Busy = Busy + 1: Check Busy = 1, "timer procedures overlap"
    AtomicAdd B, 1: Burn 5
    Busy = Busy - 1
End Sub
Private Sub tmrC_Timer()
    Busy = Busy + 1: Check Busy = 1, "timer procedures overlap"
    AtomicAdd C, 1
    Busy = Busy - 1
End Sub
