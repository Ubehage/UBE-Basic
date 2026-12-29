Function Main() As Long
  Dim X As Long, I As Long, J As Long, N As Long, S As Long
  Do
    For I = 1 To 5
      For J = 1 To 5
        X = X + 1
        If X = 8 Then Exit Loop
      Next
    Next
  Loop
  Main = I * 10 + J
End Function
