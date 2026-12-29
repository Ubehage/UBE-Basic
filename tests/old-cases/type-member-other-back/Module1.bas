Attribute VB_Name = "Module1"
Option Explicit
Type TA
  P As TB
End Type
Type TC
  L As Long
End Type
Sub Main()
  Dim X As TA
  Console.Show
  X.P.C.L = 7
  Console.WriteLine CStr(Len(X)) & " " & CStr(X.P.C.L)
End Sub
