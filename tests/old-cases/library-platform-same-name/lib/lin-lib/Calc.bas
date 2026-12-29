Attribute VB_Name = "Calc"
Option Explicit

Private Function Helper(ByVal V As Long) As Long
  Helper = V * 2
End Function

Public Function Twice(ByVal V As Long) As Long
  Twice = Helper(V)
End Function
