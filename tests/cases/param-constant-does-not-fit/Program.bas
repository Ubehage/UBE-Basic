Function TakeByte(ByVal B As Byte) As Long
  On Error Resume Next
  TakeByte = B
End Function
Function Main() As Long
  On Error Resume Next
  Main = 4
  Main = TakeByte(300)
End Function
