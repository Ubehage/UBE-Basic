Function Main() As Long
  Dim Q As LongLong
  Dim S As String
  Q = -2147483648
  If (CLng(5) <> 5) Or (CLng(-7) <> -7) Or (CLng(2147483647) <> 2147483647) Or (CLng(Q) <> Q) Or (CLng(True) <> -1) Then Exit Function
  S = " 12 "
  If (CLng("12") <> 12) Or (CLng(S) <> 12) Or (CLng("-12") <> -12) Or (CLng("+12") <> 12) Then Exit Function
  If (CLng("2.5") <> 2) Or (CLng("3.5") <> 4) Or (CLng("1e3") <> 1000) Or (CLng("&HFF") <> 255) Then Exit Function
  S = "a:42 "
  If (CLng(Mid$(S, (InStr(S, ":") + 1))) <> 42) Then Exit Function
  If (Err.Number = 0) Then Main = 1
End Function
