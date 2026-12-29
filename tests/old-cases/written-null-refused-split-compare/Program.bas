' A Null written where VB6 gives error 94 every time stays refused (0.0.296): split-compare.
Option Explicit
Sub Main()
  Dim V As Variant
  Dim A() As String
  A = Split("a b", " ", -1, Null)
End Sub
