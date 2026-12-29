Attribute VB_Name = "Program"
' ReDim through a Variant's object (Set VV = H: ReDim VV.V(2)). VB6, measured 2026-12-21: compiles; when it runs it
' works out the bounds, reads V and gives the bounds only to that copy (Err 0, H.V keeps UBound 2), errors 438/424/91 as
' for a read. UBE compiles it and fails with error 10 when it runs (owner's decision, 2026-12-21; the number is the
' agent's), the other errors as VB6. Before 0.0.290: "V is not an array; ReDim needs the name of an array"; an earlier
' round of 0.0.290 refused it when compiling.
Option Explicit
Sub Main()
  Dim H As New Holder
  Dim VV As Variant
  Console.Show
  On Error Resume Next
  H.V = Array(1, 2, 3)
  Set VV = H
  ReDim VV.V(2)
  Console.WriteLine "ReDim VV.V " & Err.Number & " " & UBound(H.V)
  Err.Clear
  ReDim VV.Nope(2)
  Console.WriteLine "Nope " & Err.Number
  Err.Clear
  VV = 5
  ReDim VV.V(2)
  Console.WriteLine "5 " & Err.Number
End Sub
