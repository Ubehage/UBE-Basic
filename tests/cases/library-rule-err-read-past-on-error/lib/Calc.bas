Attribute VB_Name = "Calc"
Option Explicit

Public Function One(ByVal Flag As Boolean) As Long
  If Flag Then GoTo Skip
  On Error Resume Next
Skip:
  One = Err.Number
End Function
