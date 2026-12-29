Const N As Long = 3
Type TC
  V(N * 2) As Byte
End Type
Function Main() As Long
  Dim C As TC
  Main = Len(C) * 10 + UBound(C.V)
End Function
