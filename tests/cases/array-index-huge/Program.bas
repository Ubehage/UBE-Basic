Function Main() As Long
  On Error Resume Next
  Dim A(3) As Long, Q As LongLong
  Q = 9223372036854775807
  A(Q) = 1
  If Err = 9 Then Main = 1
  Err.Clear
  A(Q * 2 - Q * 2 + 4) = 1
  If Err = 6 Then Main = Main + 2
  Err.Clear
  A(-Q - 1) = 1
  If Err = 9 Then Main = Main + 4
End Function
