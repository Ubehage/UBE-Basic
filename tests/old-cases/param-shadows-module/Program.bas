Dim G As Long
Function Twice(ByVal G As Long) As Long
  Twice = G * 2
End Function
Function Main() As Long
  G = 3
  Main = Twice(10) + G
End Function
