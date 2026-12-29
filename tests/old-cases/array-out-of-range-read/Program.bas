Function Main() As Long
  On Error Resume Next
  Dim B(1 To 5) As Long, I As Long, X As Long
  X = 5
  X = B(I)
  Main = Err * 10 + X
End Function
