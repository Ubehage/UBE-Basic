Attribute VB_Name = "Program"
' Friend after a declaration and a colon in a class (Dim X As Long: Friend Sub F(); VB6, measured 2026-12-21: Expected:
' statement or end of statement). Before 0.0.290: "Nothing more was expected on this line".
Option Explicit
Sub Main()
End Sub
