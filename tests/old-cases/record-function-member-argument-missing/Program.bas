'VB6: Argument not optional (measured 2026-12-18).
Type TA
  B As Byte
  L As Long
End Type
Function MakeS(ByVal N As Long) As TA
  MakeS.L = N
End Function
Function Main() As Long
  Main = MakeS.L
End Function
