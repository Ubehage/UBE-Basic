Function Main() As Long
  Dim X As Long
  Dim B As Byte
  Dim Y As Long
  On Error GoTo Fail
  X = 1 \ X
  Main = Main + 1000
  Exit Function
Fail:
  Y = 300
  B = Y
  Main = Err.Number
  Resume Next
End Function
