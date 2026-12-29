Function Main() As Long
  On Error Resume Next
  Dim I As Long128
  Dim N As Long

  For I = 170141183460469231731687303715884105720 To 170141183460469231731687303715884105727
    N = (N + 1)
  Next I
  Main = N
End Function
