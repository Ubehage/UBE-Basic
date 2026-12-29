VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Ear"
Option Explicit
' The handler of EvError and EvEnd: K = 1 raises error 5 without a handler, K = 2 is End.

Private WithEvents B As Bell

Public Sub Hook(ByVal X As Bell)
    Set B = X
End Sub

Private Sub B_Ring(ByVal K As Long)
    Console.WriteLine "ring " & K
    If K = 1 Then Err.Raise 5
    If K = 2 Then End
End Sub

Private Sub Class_Terminate()
    Console.WriteLine "term ear (must not show)"
End Sub
