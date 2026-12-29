Function Depth(ByVal N As Long) As Long
  Dim A() As Long
  ReDim A(N)
  A(N) = N
  If N > 0 Then Depth = Depth(N - 1)
  Depth = Depth + A(N) + UBound(A)
End Function

Function Main() As Long
  Main = Depth(10)
End Function
