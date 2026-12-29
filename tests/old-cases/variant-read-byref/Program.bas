' A Variant for a ByRef Long parameter: VB6 says ByRef argument type mismatch; (V) passes a copy.
Option Explicit
Sub Bump(N As Long)
  N = N + 1
End Sub
Sub Main()
  Dim V
  Bump V
End Sub
