Function Main() As Long
  On Error Resume Next
  Dim Q As LongLong
  Q = PeekByte(8)
  If Err = 5 Then Main = Main + 1
  Err.Clear
  Q = PeekInteger(8)
  If Err = 5 Then Main = Main + 2
  Err.Clear
  Q = PeekLong(8)
  If Err = 5 Then Main = Main + 4
  Err.Clear
  Q = PeekLongLong(8)
  If Err = 5 Then Main = Main + 8
  Err.Clear
  Q = PeekLongPtr(8)
  If Err = 5 Then Main = Main + 16
End Function
