Attribute VB_Name = "Program"
' ReDim through an object As Object (Dim O As Object: Set O = H: ReDim O.V(2); VB6, measured
' 2026-12-21: Invalid ReDim). Before 0.0.290: "V is not an array; ReDim needs the name of an array".
Option Explicit
Sub Main()
  Dim H As New Holder
  Dim O As Object
  Set O = H
  ReDim O.V(2)
End Sub
