Function Main() As Long
  Main = Len(vbCrLf) + AscW(vbCr) * 100 + AscW(Mid$(vbCrLf, 2)) * 10000 + AscW(vbTab) * 1000000 + Len(vbNullChar & vbLf) * 100000000 + AscW(vbNullChar)
  If (AscW(vbLf) <> 10) Or (Left$(vbCrLf, 1) <> vbCr) Or (Right$(vbCrLf, 1) <> vbLf) Then Main = -1
End Function
