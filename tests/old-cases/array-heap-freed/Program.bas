Function Use() As Long
  Dim A(15000000) As Long
  A(15000000) = 1
  Use = A(15000000)
End Function
Function Main() As Long
  Dim I As Long, S As Long
  For I = 1 To 50
    S = S + Use()
  Next I
  Main = S + Err * 1000
End Function
