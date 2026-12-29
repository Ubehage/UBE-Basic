Function Main() As Long
  Dim X As Long, I As Long, J As Long, N As Long, S As Long
  For I = 1 To 2
    For J = 1 To 5
      X = X + 1
      If J = 2 Then Exit For
    Next
  Next
  Main = X * 100 + I * 10 + J
End Function
