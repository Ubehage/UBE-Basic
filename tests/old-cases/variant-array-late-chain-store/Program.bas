' A(0).Inner.X = 13, where A is an array of Variants: before 0.0.190 the compiler failed with an internal error
' (LLVM: a value taken for the place of an object; the element kept its mark as the store's target). VB6
' measured 2026-12-15.
Option Explicit
Function Make() As Variant
  Make = Array(New Thing)
End Function
Sub Main()
  Console.Show
  Dim A(1) As Variant
  Dim T As Thing
  Dim W As Variant
  Set T = New Thing
  Set T.Inner = New Thing
  Set A(0) = T
  A(0).Inner.X = 13
  Console.WriteLine "array " & CStr(T.Inner.X)
  Set W = T
  W.Inner.X = 14
  Console.WriteLine "plain " & CStr(T.Inner.X) & " " & CStr(W.Inner.X)
End Sub
