Attribute VB_Name = "Program"
' A Property Get of the module alone as a statement (GP 1; VB6, measured 2026-12-21: Invalid use of property).
' Before: compiled.
Option Explicit
Property Get GP(ByVal I As Long) As Long
  GP = I
End Property
Sub Main()
  GP 1
End Sub
