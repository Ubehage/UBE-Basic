Function B() As Byte
  On Error Resume Next
  Dim X As Long
  X = 300
  B = 7
  B = X
End Function
Function Main() As Long
  On Error Resume Next
  Main = B
End Function
