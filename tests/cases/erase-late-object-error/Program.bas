Attribute VB_Name = "Program"
' Erase through an object As Object (Erase O.V). VB6, measured 2026-12-21: compiles, reads V and empties only
' that copy (Err 0, H.V keeps UBound 2). UBE compiles it too and fails with error 10 when it runs, as the statement
' can change only a copy (owner's decision, 2026-12-21; the number is the agent's). Before 0.0.290: "V is not an array;
' Erase needs the name of an array"; an earlier round of 0.0.290 refused it when compiling.
Option Explicit
Sub Main()
  Dim H As New Holder
  Dim O As Object
  Console.Show
  On Error Resume Next
  H.V = Array(1, 2, 3)
  Set O = H
  Erase O.V
  Console.WriteLine "Erase O.V " & Err.Number & " " & UBound(H.V)
End Sub
