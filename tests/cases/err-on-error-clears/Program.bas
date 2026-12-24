Function Main() As Long
  Dim B As Byte
  Dim X As Long
  X = 300
  On Error Resume Next
  B = X
  On Error Resume Next
  If Err = 0 Then Main = Main + 1
  B = X
  On Error GoTo 0
  If Err = 0 Then Main = Main + 2
End Function
