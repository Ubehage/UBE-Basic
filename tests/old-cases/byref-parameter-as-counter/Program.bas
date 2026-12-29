Sub CountTo3(V As Long)
  For V = 1 To 3
  Next
End Sub
Function Main() As Long
  Dim X As Long
  X = 1
  CountTo3 X
  Main = X
End Function
