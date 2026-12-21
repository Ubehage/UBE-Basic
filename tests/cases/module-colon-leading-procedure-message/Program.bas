Attribute VB_Name = "Program"
' A Sub after a colon at the start of a line (: Sub F(); VB6, measured 2026-12-21: Expected: statement or end of
' statement). Before: "Only a Sub or a Function can be written here".
Option Explicit
: Sub F()
End Sub
Sub Main()
End Sub
