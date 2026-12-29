Function Main() As Long
  On Error Resume Next
  Dim M(1 To 2, 1 To 3) As Long, I As Long, X As Long
  I = 2
  X = UBound(M, I)
  I = 3
  X = UBound(M, I)
  Main = Err * 10 + X
End Function
