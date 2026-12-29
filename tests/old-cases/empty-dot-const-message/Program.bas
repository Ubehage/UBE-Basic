Attribute VB_Name = "Program"
' A name after Empty and a dot in a constant's value (Const CL As Long = Empty.X; VB6, measured 2026-12-21: Syntax
' error). Before 0.0.290: "Empty is a Function here".
Option Explicit
Const CL As Long = Empty.X
Sub Main()
End Sub
