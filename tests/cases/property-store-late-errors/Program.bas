Attribute VB_Name = "Program"
' The errors of stores through a path of names that reach the object late (As Object, a Variant), as VB6 gives them
' when the program runs (measured 2026-12-21, the same program): a field given arguments, 451 (438 for a field that
' holds an object: its default member); no such member, 438; too many arguments, 450; Let into a Set-only property,
' 438; Set into a Let-only one, 450. Before 0.0.290 a field given arguments gave 450.
Option Explicit
Sub Main()
  Dim O As Object
  Dim K As New Kid
  Dim H As New Holder
  Dim V(1) As Variant
  Console.Show
  On Error Resume Next
  K.VA = Array(1, 2, 3)
  Set O = K
  O.VA(1) = 11
  Console.WriteLine "a21 " & Err.Number & " " & K.VA(1): Err.Clear
  Set H.K = New Kid
  H.K.VA = Array(1, 2, 3)
  Set O = H
  O.K.VA(2) = 12
  Console.WriteLine "a21b " & Err.Number & " " & H.K.VA(2): Err.Clear
  V(1) = K.VA
  V(1)(0) = 13
  Console.WriteLine "a21c " & Err.Number & " " & V(1)(0): Err.Clear
  O.Nope.W(1) = 2
  Console.WriteLine "n3 " & Err.Number: Err.Clear
  O.W(1, 2) = 2
  Console.WriteLine "n4 " & Err.Number: Err.Clear
  O.M(1) = 2
  Console.WriteLine "n5 " & Err.Number & " " & O.M: Err.Clear
  Set O = New Kid
  O.OK(1) = New Kid
  Console.WriteLine "n7 " & Err.Number: Err.Clear
  Set O.W(1) = New Kid
  Console.WriteLine "n8 " & Err.Number: Err.Clear
  Set K.KK = New Kid
  Set O = K
  Set O.KK(1) = Nothing
  Console.WriteLine "d12 " & Err.Number & (K.KK Is Nothing): Err.Clear
  O.KK(1) = 5
  Console.WriteLine "d12b " & Err.Number: Err.Clear
  Set O.M(1) = Nothing
  Console.WriteLine "d12c " & Err.Number: Err.Clear
  Set O.VA(1) = Nothing
  Console.WriteLine "d12d " & Err.Number: Err.Clear
End Sub
