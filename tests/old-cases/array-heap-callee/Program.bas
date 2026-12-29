Function Big() As Long
  Dim A(100000000) As Long
  A(5) = 1
  Big = A(5)
End Function
Function Main() As Long
  Dim X As Long
  X = Big()
  Main = Err * 10 + X
End Function
