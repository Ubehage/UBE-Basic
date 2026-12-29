Type TA
  L As Long
End Type
Function Sum(ByVal N As Long) As Long
  Dim X As TA
  X.L = N
  If N > 0 Then Sum = Sum(N - 1)
  Sum = Sum + X.L
End Function
Function Main() As Long
  Main = Sum(5)
End Function
