Sub SetByte(B As Byte)
  On Error Resume Next
  Dim Big As Long
  Big = 300
  B = 7
  B = Big
End Sub
Function Main() As Long
  On Error Resume Next
  Dim Bt As Byte
  Bt = 1
  SetByte Bt
  Main = Bt
End Function
