Attribute VB_Name = "Program"
' Set into a name after Nothing and a dot (Set Nothing.X = Nothing; VB6, measured 2026-12-21: Syntax error). Before:
' "The name of an object variable was expected after Set."
Option Explicit
Sub Main()
  Set Nothing.X = Nothing
End Sub
