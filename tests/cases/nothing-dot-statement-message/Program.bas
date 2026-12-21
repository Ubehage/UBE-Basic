Attribute VB_Name = "Program"
' A name after Nothing and a dot as a statement (Nothing.X; VB6, measured 2026-12-21: Syntax error). Before:
' '"Nothing" is not supported yet.'
Option Explicit
Sub Main()
  Nothing.X
End Sub
