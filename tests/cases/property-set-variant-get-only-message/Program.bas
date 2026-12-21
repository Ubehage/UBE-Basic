Attribute VB_Name = "Program"
' Set into a property with only a Get that gives a Variant (Set P.G = New Kid; VB6, measured 2026-12-21:
' compiles, error 424 when it runs, as G gives no object). Before 0.0.290: "(VB6: Can't assign to read-only
' property)".
Option Explicit
Sub Main()
  Dim P As New VP
  Set P.G = New Kid
End Sub
