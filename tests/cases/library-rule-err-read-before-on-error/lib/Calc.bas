Attribute VB_Name = "Calc"
Option Explicit

Public Function One() As Long
  One = 1
  One = (One + Err.Number)
  On Error Resume Next
  One = (One + Err.Number)
End Function
