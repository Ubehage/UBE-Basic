Function Main() As Long
  On Error Resume Next
  Dim S As String
  Dim A As LongLong
  S = "old"
  A = 9223372036854775807
  S = "x" & (A + 1)
  If Err.Number = 6 And S = "old" Then Main = 1
End Function
