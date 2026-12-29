' A Null written where VB6 gives error 94 every time stays refused (0.0.296): instrrev-compare.
Option Explicit
Sub Main()
  Dim V As Variant
  Dim A() As String
  V = InStrRev("abc", "b", -1, Null)
End Sub
