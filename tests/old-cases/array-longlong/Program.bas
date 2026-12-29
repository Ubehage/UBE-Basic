Function Main() As Long
  Dim Q(1) As LongLong, P(2) As LongPtr
  Q(1) = 1099511627776
  P(2) = Q(1) * 2
  Main = P(2) \ 137438953472
End Function
