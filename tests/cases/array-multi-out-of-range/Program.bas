Function Main() As Long
  On Error Resume Next
  Dim M(1 To 2, 1 To 3) As Long, I As Long
  I = 3
  M(I, 1) = 1
  If Err = 9 Then Main = 1
  Err.Clear
  M(1, I + 1) = 1
  If Err = 9 Then Main = Main + 2
End Function
