' A Null written where VB6 gives error 94 every time stays refused (0.0.296): replace-start.
Option Explicit
Sub Main()
  Dim V As Variant
  Dim A() As String
  V = Replace("abc", "a", "b", Null)
End Sub
