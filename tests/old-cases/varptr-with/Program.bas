Type TA
  B As Byte
  L As Long
End Type
Function Main() As Long
  Dim X As TA
  With X
    If VarPtr(.L) = VarPtr(X.L) Then Main = 1
  End With
End Function
