' StrComp's arguments cannot be named, as in VB6 (Syntax error, measured 2026-12-13).
Option Explicit
Sub Main()
  Dim I As Integer
  I = StrComp("a", "b", Compare:=vbTextCompare)
End Sub
