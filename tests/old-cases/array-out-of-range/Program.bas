Function Main() As Long
  On Error Resume Next
  Dim B(1 To 5) As Long, I As Long
  I = 6
  B(I) = 1
  I = 0
  B(I) = 1
  Main = Err + B(1) + B(5)
End Function
