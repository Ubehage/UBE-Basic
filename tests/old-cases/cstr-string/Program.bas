Function Main() As Long
  Dim S As String
  Dim T As String
  S = "abc"
  T = CStr(S)
  Mid$(S, 1, 1) = "x"
  If (T <> "abc") Or (S <> "xbc") Then Exit Function
  If (CStr("") <> "") Or (Len(CStr("a")) <> 1) Or (CStr(S & "d") <> "xbcd") Then Exit Function
  Main = 1
End Function
