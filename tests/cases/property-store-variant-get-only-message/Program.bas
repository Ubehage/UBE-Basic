Attribute VB_Name = "Program"
' A value stored into a property with only a Get that gives a Variant (P.G = 5; VB6, measured
' 2026-12-21: compiles, error 424 when it runs, as G gives no object). Before 0.0.290: "(VB6: Can't assign to read-only
' property)".
Option Explicit
Sub Main()
  Dim P As New VP
  P.G = 5
End Sub
