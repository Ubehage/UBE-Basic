Attribute VB_Name = "Program"
' ReDim of an object's Variant field (ReDim H.V(2); VB6, measured 2026-12-21: Method or data member not found).
' Before: compiled.
Option Explicit
Sub Main()
  Dim H As New Holder
  ReDim H.V(2)
End Sub
