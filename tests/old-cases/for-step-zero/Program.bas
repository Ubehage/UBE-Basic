Function Main() As Long
  Dim X As Long, I As Long, J As Long, N As Long, S As Long
  For I = 1 To 3 Step 0
    X = X + 1
    If X = 5 Then Exit For
  Next
  Main = X * 10 + I
End Function
