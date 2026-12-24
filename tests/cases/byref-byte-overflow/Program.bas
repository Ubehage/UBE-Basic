Sub IncByte(V As Byte)
  On Error Resume Next
  V = V + 1
End Sub
Function Main() As Long
  On Error Resume Next
  Dim Bt As Byte
  Bt = 255
  IncByte Bt
  Main = Bt
End Function
