Type TA
  B As Byte
  L As Long
End Type
Function Main() As Long
  Dim X As TA
  Main = Len(X) + X
End Function
