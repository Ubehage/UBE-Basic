Attribute VB_Name = "Program"
' ReDim through the object a Variant field holds (ReDim H.V.VA(5)). VB6, measured 2026-12-21: compiles and changes
' nothing (H.K.VA keeps UBound 2). UBE compiles it and fails with error 10 when it runs (owner's decision, 2026-12-21;
' the number is the agent's). Before 0.0.290: "H.V is no object, so no name can follow it after a dot"; an earlier
' round of 0.0.290 refused it when compiling.
Option Explicit
Sub Main()
  Dim H As New Holder
  Console.Show
  On Error Resume Next
  Set H.K = New Kid
  Set H.V = H.K
  H.K.VA = Array(1, 2, 3)
  ReDim H.V.VA(5)
  Console.WriteLine "ReDim H.V.VA " & Err.Number & " " & UBound(H.K.VA)
End Sub
