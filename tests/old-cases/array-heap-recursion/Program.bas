Dim P As LongLong
Function Deep(ByVal N As Long) As Long
  Dim A(262143) As Long
  P = VarPtr(A(0))
  A(262143) = N
  If N < 200 Then Deep = Deep(N + 1)
  Deep = Deep + A(262143)
End Function
Function Main() As Long
  Main = Deep(1) + Err
End Function
