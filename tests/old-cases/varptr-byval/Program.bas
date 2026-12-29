Function AddressOf1(ByVal A As Long) As LongPtr
  AddressOf1 = VarPtr(A)
End Function
Function Main() As Long
  Dim L As Long
  If AddressOf1(L) <> VarPtr(L) Then Main = 1
End Function
