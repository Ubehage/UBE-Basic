Attribute VB_Name = "Program"
' Set into a property with a Property Let and a Get that gives a Variant (Set P.Y = New Kid; VB6,
' measured 2026-12-21: compiles, sends the Set to the default member of the object the Get gives, error 424 when the
' Variant holds none). Before 0.0.290: "(VB6: Can't assign to read-only property)".
Option Explicit
Sub Main()
  Dim P As New VP
  Set P.Y = New Kid
End Sub
