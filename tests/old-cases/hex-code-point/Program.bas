Private Function CodePointName(ByVal Code As Long) As String
  Dim Digits As String

  Digits = Hex$(Code)
  If (Len(Digits) < 4) Then Digits = (String$((4 - Len(Digits)), "0") & Digits)
  CodePointName = "U+" & Digits
End Function

Function Main() As Long
  If (CodePointName(160) <> "U+00A0") Or (CodePointName(&H1F600) <> "U+1F600") Or (CodePointName(65279) <> "U+FEFF") Then Exit Function
  Main = 1
End Function
