' A Null written where VB6 gives error 94 every time stays refused (0.0.296): instr-start.
Option Explicit
Sub Main()
  Dim V As Variant
  Dim A() As String
  V = InStr(Null, "abc", "b")
End Sub
