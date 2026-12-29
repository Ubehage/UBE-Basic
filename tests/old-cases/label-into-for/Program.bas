Function Main() As Long
  Dim I As Long
  Dim N As Long
  For I = 1 To 3
Inside:
    N = N + 1
  Next I
  If N < 10 Then
    I = 1
    GoTo Inside
  End If
  Main = N * 100 + I
End Function
