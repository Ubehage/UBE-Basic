Function Main() As Long
  On Error Resume Next
  Dim X As LongLong

  Main = 3
  X = 1 + -&H8000000000000000
  If X <> 0 Then Main = 1
  X = -&H8000000000000001
  If X = 9223372036854775807 Then Main = Main + 4
End Function
