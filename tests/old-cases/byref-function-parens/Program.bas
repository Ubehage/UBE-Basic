Function AddOne(V As Long) As Long
  V = V + 1
  AddOne = V
End Function
Function Main() As Long
  Dim X As Long
  X = 1
  Dim Y As Long
  Y = AddOne((X))
  Main = X * 10 + Y
End Function
