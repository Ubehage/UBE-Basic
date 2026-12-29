Attribute VB_Name = "Module1"
Option Explicit
Type TC
  L As Long
End Type
Sub Main()
  Dim X As TB
  Console.Show
  X.C.L = 4
  Console.WriteLine CStr(Len(X)) & " " & CStr(X.C.L)
End Sub
