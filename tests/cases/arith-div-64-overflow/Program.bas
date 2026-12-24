Function Main() As Long
  On Error Resume Next
  Main = 4
  If ((-9223372036854775807 - 1) \ -1) - 1 = 9223372036854775807 Then Main = 1
End Function
