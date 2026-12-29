Function Main() As Long
  On Error Resume Next
  Dim A(3) As Integer, L As Long
  L = 40000
  A(1) = L
  Main = Err * 10 + A(1)
End Function
