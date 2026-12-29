Function Main() As Long
  On Error Resume Next
  Dim X As Long, I As Long, J As Long, N As Long, S As Long
  I = 7
  For I = 1 To 3 Step 9223372036854775807 * 9223372036854775807 * 9223372036854775807
    X = X + 1
  Next
  Main = X * 100 + I
End Function
