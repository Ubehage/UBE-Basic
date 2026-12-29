Attribute VB_Name = "Program"
' ReDim through a member of an object As Object (ReDim O.K.VA(5)). VB6, measured 2026-12-21: compiles and changes
' nothing (H.K.VA keeps UBound 2; error 91 when O.K is Nothing). UBE compiles it and fails with error 10 when it runs
' (owner's decision, 2026-12-21; the number is the agent's), 91 for Nothing as VB6. Before 0.0.290: "O.K is no object,
' so no name can follow it after a dot"; an earlier round of 0.0.290 refused it when compiling.
Option Explicit
Sub Main()
  Dim H As New Holder
  Dim O As Object
  Console.Show
  On Error Resume Next
  Set H.K = New Kid
  H.K.VA = Array(1, 2, 3)
  Set O = H
  ReDim O.K.VA(5)
  Console.WriteLine "ReDim O.K.VA " & Err.Number & " " & UBound(H.K.VA)
  Err.Clear
  Set H.K = Nothing
  ReDim O.K.VA(5)
  Console.WriteLine "Nothing " & Err.Number
End Sub
