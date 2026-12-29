Sub Deeper()
  Deeper
End Sub
Function Main() As Long
  Dim B As Byte
  Dim Y As Long
  On Error GoTo Fail
  Y = 300
  B = Y
  Deeper
  Main = Main + Err.Number
  Exit Function
Fail:
  Main = Main + Err.Number
  Resume Next
End Function
