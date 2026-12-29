Type TA
  B As Byte
  L As Long
End Type
Function Sum(ByVal N As Long) As TA
  If N > 0 Then Sum = Sum(N - 1)
  Sum.L = Sum.L + N
End Function
Function Main() As Long
  Main = Sum(5).L
End Function
