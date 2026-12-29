Attribute VB_Name = "Program"
' ReDim through the object an element of an array of Variants holds (ReDim A(1).V(5)). VB6, measured 2026-12-21:
' compiles and changes nothing (H.V keeps UBound 2; 424 when the element holds no object). UBE compiles it and fails
' with error 10 when it runs (owner's decision, 2026-12-21; the number is the agent's), 424 as VB6. Before 0.0.290: "V
' is not an array"; an earlier round of 0.0.290 refused it when compiling.
Option Explicit
Sub Main()
  Dim H As New Holder
  Dim A(1) As Variant
  Console.Show
  On Error Resume Next
  Set A(1) = H
  H.V = Array(1, 2, 3)
  ReDim A(1).V(5)
  Console.WriteLine "ReDim A(1).V " & Err.Number & " " & UBound(H.V)
  Err.Clear
  ReDim A(0).V(5)
  Console.WriteLine "Empty " & Err.Number
End Sub
