Function Main() As Long
  Dim I As Long
  Dim N As Long
  For I = 10 To 1 Step -3
Inside:
    N = N + 1
    If N > 50 Then Exit For
  Next I
  If N < 8 Then
    I = 20
    GoTo Inside
  End If
  Main = N * 100 + I
End Function
