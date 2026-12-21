Attribute VB_Name = "Program"
' Two dots after an element (R(1)..K = 1; VB6, measured 2026-12-21: Syntax error). Before: "a member of ), or a Sub,
' Function or variable when ) is a module".
Option Explicit
Type TR
  K As Long
End Type
Sub Main()
  Dim R(2) As TR
  R(1)..K = 1
End Sub
