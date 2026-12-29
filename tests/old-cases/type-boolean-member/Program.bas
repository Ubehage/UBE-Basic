Type TF
  F As Boolean
  B As Byte
End Type
Function Main() As Long
  Dim X As TF
  X.F = 5
  If X.F = True Then Main = 1
End Function
