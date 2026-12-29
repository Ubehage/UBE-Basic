Attribute VB_Name = "Program"
' A value stored into a name after Nothing and a dot (Nothing.X = 1; VB6, measured 2026-12-21: Syntax error). Before:
' '"Nothing" is not supported yet.'
Option Explicit
Sub Main()
  Nothing.X = 1
End Sub
