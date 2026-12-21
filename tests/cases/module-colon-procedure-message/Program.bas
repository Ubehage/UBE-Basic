Attribute VB_Name = "Program"
' A Sub after a colon behind a module's declaration (Dim X As Long: Sub Main(); VB6, measured 2026-12-21: Expected:
' statement or end of statement). Before 0.0.290 every colon there was refused.
Option Explicit
Dim X As Long: Sub Main()
End Sub
