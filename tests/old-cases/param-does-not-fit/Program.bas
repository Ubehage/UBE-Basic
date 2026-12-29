Function TakeByte(ByVal B As Byte) As Long
  On Error Resume Next
  TakeByte = B
End Function
Function Main() As Long
  On Error Resume Next
  Dim Y As Long
  Y = 300
  Main = 4
  Main = TakeByte(Y)
End Function
