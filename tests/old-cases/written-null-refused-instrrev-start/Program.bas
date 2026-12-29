' A Null written where VB6 gives error 94 every time stays refused (0.0.296): instrrev-start.
Option Explicit
Sub Main()
  Dim V As Variant
  Dim A() As String
  V = InStrRev("abc", "b", Null)
End Sub
