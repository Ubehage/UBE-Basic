Dim N As Long
Function Next1() As Long
  N = N + 1
  Next1 = N
End Function
Function Main() As Long
  Main = Next1 + Next1 * 10
End Function
