VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Bell"
Option Explicit
' The source of EvError and EvEnd (EvError lists the handler's class first).

Implements Face

Public Event Ring(ByVal K As Long)

Private Sub Face_Show()
End Sub

Public Sub Go(ByVal K As Long)
    RaiseEvent Ring(K)
    Console.WriteLine "after RaiseEvent (must not show)"
End Sub
