Sub Inc(V As Long)
  V = V + 1
End Sub
Function Main() As Long
  Dim I As Long, N As Long
  For I = 1 To 10
    Inc I
    N = N + 1
  Next I
  Main = N * 100 + I
End Function
