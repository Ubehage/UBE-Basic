Attribute VB_Name = "Calc"
Option Explicit

Public Function One() As Long
  On Error Resume Next
  One = Two()
End Function

Private Function Two() As Long
  Two = Three()
End Function

Private Function Three() As Long
  Three = 1
  Err.Raise 5, "Calc", "own text"
End Function
