' Property(1) = 5 as a statement: VB6 refuses it (Syntax error, measured 2026-12-14), as UBE does (0.0.178);
' the array named Property can be read.
Option Explicit
Sub Main()
  Dim Property(2) As Long
  Property(1) = 5
End Sub
