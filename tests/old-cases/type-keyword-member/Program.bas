Type TK
  B As Byte
  Long As Long
End Type
Function Main() As Long
  Dim X As TK
  X.Long = 12
  Main = X.Long + X.B
End Function
