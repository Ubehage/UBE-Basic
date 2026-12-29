Private Function Add(ByVal X As Long, _
                     ByVal Y As Long) As Long
  Add = X + Y
End Function
Function Main() As Long
  Dim A As Long, _
      B As Long
  Dim C As Long
  A = 1 + _
      2
  B = Add(10, _
          20)
  ' a comment that ends in _
  C = 100
  Rem another one _
  C = C + 1000
  If (A = 3) And _
     (B = 30) Then C = C + 5
  Main = A + B * 10 + C * 1000
End Function
