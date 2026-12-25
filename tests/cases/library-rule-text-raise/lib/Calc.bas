Attribute VB_Name = "Calc"
Option Explicit

Public Function One() As Long
  On Error GoTo Failed
  One = 1
  Exit Function
Failed:
  Err.Raise 5, "Calc", "own text"
End Function
