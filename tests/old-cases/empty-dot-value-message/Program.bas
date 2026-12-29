Attribute VB_Name = "Program"
' A name after Empty and a dot in a value (L = Empty.X; VB6, measured 2026-12-21: Syntax error). Before 0.0.290 it
' compiled and ran.
Option Explicit
Sub Main()
  Dim L As Long
  L = Empty.X
End Sub
