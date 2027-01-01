VERSION 5.00
Begin VB.Form G1
   Caption = "O3 first"
   ClientWidth = 3600
   ClientHeight = 900
   StartUpPosition = 0
   ClientLeft = 300
   ClientTop = 300
   Begin VB.Timer tmr1
      Left = 100
      Top = 100
      Interval = 100
   End
End
Attribute VB_Name = "G1"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub tmr1_Timer()
    Dim n As Long
    tmr1.Enabled = False
    G2.Show vbModal
    Open App.Path & "\O3.log" For Append As #1
    Print #1, "back in the first"
    On Error Resume Next
    G4.Show
    n = Err.Number
    Print #1, "Show gives " & n
    Err.Clear
    G2.Show
    If Err.Number <> 0 Then n = Err.Number
    Print #1, IIf(n = 0 And Me.Enabled, "RESULT PASS 2", "RESULT FAIL")
    Close #1
    Unload G2: Unload G4: Unload Me
End Sub
