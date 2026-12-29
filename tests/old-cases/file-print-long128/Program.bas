Function Main() As Long
  Dim N As Long128
  Dim L As LongLong

  N = 21
  L = 21
  Open "long128.txt" For Output As #1
  Print #1, L
  Print #1, N
  Print #1, N; L; -N
  N = -1180591620717411303424
  Print #1, N; -N
  Close #1
End Function
