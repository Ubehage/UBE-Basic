Attribute VB_Name = "Program"
' ReDim through an object field As Object (ReDim H.O.V(2); VB6, measured 2026-12-21: Invalid
' ReDim). Before 0.0.290: "H.O is no object, so no name can follow it after a dot".
Option Explicit
Sub Main()
  Dim H As New Holder
  Set H.O = H
  ReDim H.O.V(2)
End Sub
