Function Main() As Long
  Dim A As LongLong
  Dim B As LongLong
  A = 9223372036854775807
  B = -9223372036854775808
  If (A & "") = "9223372036854775807" And (B & "") = "-9223372036854775808" Then Main = 1
End Function
