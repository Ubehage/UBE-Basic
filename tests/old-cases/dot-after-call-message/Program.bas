Attribute VB_Name = "Program"
' A dot with no name after a call (MakeH(). = 1; VB6, measured 2026-12-21: Syntax error). Before: "a member of ), or a
' Sub, Function or variable when ) is a module".
Option Explicit
Function MakeH() As Holder
  Set MakeH = New Holder
End Function
Sub Main()
  MakeH(). = 1
End Sub
