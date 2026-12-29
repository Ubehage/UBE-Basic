Function Main() As Long
  Dim D(1, 2, 3) As Integer, I As Long, J As Long, K As Long, S As Long
  For I = 0 To 1
    For J = 0 To 2
      For K = 0 To 3
        D(I, J, K) = I * 100 + J * 10 + K
      Next K
    Next J
  Next I
  For I = 0 To 1
    For J = 0 To 2
      For K = 0 To 3
        If D(I, J, K) = I * 100 + J * 10 + K Then S = S + 1
      Next K
    Next J
  Next I
  Main = S
End Function
