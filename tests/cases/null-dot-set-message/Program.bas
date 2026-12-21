Attribute VB_Name = "Program"
' Set into a name after Null and a dot (Set Null.X = Nothing; VB6, measured 2026-12-21: Syntax error). Before 0.0.290:
' "There is no module called Null".
Option Explicit
Sub Main()
  Set Null.X = Nothing
End Sub
