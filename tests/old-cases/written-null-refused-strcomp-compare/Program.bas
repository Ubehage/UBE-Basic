' A Null written where VB6 gives error 94 every time stays refused (0.0.296): strcomp-compare.
Option Explicit
Sub Main()
  Dim V As Variant
  Dim A() As String
  V = StrComp("a", "b", Null)
End Sub
