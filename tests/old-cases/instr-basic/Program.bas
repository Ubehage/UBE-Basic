Function Main() As Long
  Dim S As String
  Dim N As Long
  S = "abcabc"
  If (InStr(S, "c") <> 3) Or (InStr(S, "bc") <> 2) Or (InStr("abc", "x") <> 0) Or (InStr("abc", "") <> 1) Then Exit Function
  If (InStr("", "") <> 0) Or (InStr("", "a") <> 0) Or (InStr("abc", "abcd") <> 0) Or (InStr("aBc", "b") <> 0) Then Exit Function
  N = 4
  If (InStr(1, S, "c") <> 3) Or (InStr(N, S, "c") <> 6) Or (InStr(N, S, "a") <> 4) Or (InStr(7, S, "a") <> 0) Then Exit Function
  If (InStr(3, "abc", "") <> 3) Or (InStr(4, "abc", "") <> 4) Or (InStr(5, "abc", "") <> 5) Then Exit Function
  If (InStr(1, "", "") <> 0) Or (InStr(2, "", "") <> 0) Or (InStr(S, S & "") <> 1) Then Exit Function
  If (Err.Number = 0) Then Main = 1
End Function
