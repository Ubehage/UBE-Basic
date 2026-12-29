Function Twice(ByVal P As LongPtr) As LongPtr
  Twice = P * 2
End Function
Function Main() As Long
  Dim P As LongPtr
  P = 4000000000
  P = Twice(P) \ 1000000000
  Main = P * 5 + 2
End Function
