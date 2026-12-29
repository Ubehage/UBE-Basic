Type TP
  B As Byte
  P As LongPtr
End Type
Function Main() As Long
  Dim X As TP
  Main = Len(X) * 100 + LenB(X)
End Function
