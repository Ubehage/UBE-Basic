Function R(ByVal N As Long) As Long
  Dim A(10) As Long
  A(N) = N
  If N < 10 Then R = R(N + 1)
  R = R + A(N)
End Function
Function Main() As Long
  Main = R(0)
End Function
