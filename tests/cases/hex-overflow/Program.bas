Function Main() As Long
  On Error Resume Next
  Dim S As String
  Dim LL As LongLong
  LL = 9223372036854775807
  S = "unset"
  S = Hex$(LL + 1)
  If (Err.Number = 6) And (S = "unset") Then Main = 1
End Function
