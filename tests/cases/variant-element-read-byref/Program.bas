' An element of a Variant array for a ByRef Long parameter: VB6 says ByRef argument type mismatch; (VA(1)) passes a copy.
Option Explicit
Sub Bump(N As Long)
  N = N + 1
End Sub
Sub Main()
  Dim VA(2) As Variant
  Bump VA(1)
End Sub
