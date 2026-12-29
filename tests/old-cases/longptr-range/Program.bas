Function Main() As Long
  Dim P As LongPtr
  P = 9223372036854775807
  If P = 9223372036854775807 Then Main = Main + 1
  P = -9223372036854775807 - 1
  If P < -9223372036854775806 Then Main = Main + 2
End Function
