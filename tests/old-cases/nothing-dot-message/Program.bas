Attribute VB_Name = "Program"
' A name after Nothing and a dot in a value (L = Nothing.X; VB6, measured 2026-12-21: Syntax error).
Option Explicit
Sub Main()
  Dim L As Long
  L = Nothing.X
End Sub
