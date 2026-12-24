Const MINUS As Integer = -1

Function Main() As Long
  On Error Resume Next
  Dim LL As LongLong
  Dim I As Integer
  Dim S As String
  LL = -1
  If (Oct$(LL) <> "1777777777777777777777") Or (Oct(-1) <> "1777777777777777777777") Then Exit Function
  If (Oct$(MINUS) <> "1777777777777777777777") Then Exit Function
  LL = -9223372036854775807 - 1
  If (Oct$(LL) <> "1000000000000000000000") Or (Oct$(9223372036854775807) <> "777777777777777777777") Then Exit Function
  I = -1
  If (Oct$(I) <> "177777") Or (Oct$(I + 0) <> "1777777777777777777777") Then Exit Function
  If (Oct$(&O777) <> "777") Or (Oct$(&HFF) <> "377") Or (Oct$(1) <> "1") Then Exit Function
  LL = 9223372036854775807
  S = "unset"
  S = Oct$(LL + 1)
  If (Err.Number = 6) And (S = "unset") Then Main = 1
End Function
