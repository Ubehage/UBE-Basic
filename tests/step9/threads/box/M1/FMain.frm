VERSION 5.00
Begin VB.Form FMain
   Caption = "M1 menu"
   ClientWidth = 4500
   ClientHeight = 2400
   StartUpPosition = 2
   Begin VB.Timer tmrA
      Left = 0
      Top = 0
      Interval = 100
   End
   Begin VB.Menu mnuFile
      Caption = "&File"
      Begin VB.Menu mnuOne
         Caption = "&One"
      End
      Begin VB.Menu mnuTwo
         Caption = "&Two"
      End
      Begin VB.Menu mnuThree
         Caption = "T&hree"
      End
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Private N As Long
Private Sub tmrA_Timer()
    N = N + 1: AtomicExchange Ticks, N
    mnuTwo.Caption = "Two " & N
End Sub
