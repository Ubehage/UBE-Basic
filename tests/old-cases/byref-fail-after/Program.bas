Function AddOne(V As Long) As Long
  On Error Resume Next
  V = V + 1
  AddOne = V
End Function
Function Main() As Long
  On Error Resume Next
  Dim X As Long
  X = 1
  Dim Bt As Byte
  Bt = 4
  Bt = AddOne(X) + 300
  Main = X * 10 + Bt
End Function
