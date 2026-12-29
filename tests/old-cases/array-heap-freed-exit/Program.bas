Function Use(ByVal N As Long) As Long
  Dim A(15000000) As Long
  Use = 1
  If N > 0 Then Exit Function
  Use = 2
End Function
Function Main() As Long
  Dim I As Long, S As Long
  For I = 1 To 50
    S = S + Use(I)
  Next I
  Main = S + Err * 1000
End Function
