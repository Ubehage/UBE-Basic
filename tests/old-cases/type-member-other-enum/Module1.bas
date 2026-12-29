Attribute VB_Name = "Module1"
Option Explicit
Type TC
  E As EB
End Type
Sub Main()
  Dim X As TB
  Console.Show
  X.C.E = Two
  Console.WriteLine CStr(Len(X)) & " " & CStr(X.C.E)
End Sub
