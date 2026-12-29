Attribute VB_Name = "Program"
' A Declare after a colon behind a module's declaration (VB6, measured 2026-12-21: Expected: statement or end of
' statement).
Option Explicit
Dim X As Long: Private Declare Function GetTickCount Lib "kernel32" () As Long
Sub Main()
End Sub
