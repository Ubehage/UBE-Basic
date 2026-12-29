Option Explicit
Sub Main()
  Dim W As Variant
  W = Array("abc")
  Mid((W(0)), 1, 1) = "x"
End Sub
