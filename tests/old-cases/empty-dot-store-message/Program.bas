Attribute VB_Name = "Program"
' A store into a name after Empty and a dot (Empty.X = 1; VB6, measured 2026-12-21: Syntax error). Before 0.0.290 it
' compiled and ran.
Option Explicit
Sub Main()
  Empty.X = 1
End Sub
