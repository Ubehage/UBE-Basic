Function Main() As Long
  Dim N As Long
  GoTo Inside
  Select Case 5
    Case 1
      N = 10
Inside:
      N = N + 1
    Case 5
      N = N + 100
  End Select
  Main = N
End Function
