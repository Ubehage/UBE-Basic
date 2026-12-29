Function Main() As Long
  Dim S As String
  S = "😀"
  If Len(S) = 2 And AscW(S) = 55357 And AscW(Mid$(S, 2, 1)) = 56832 And (Left$(S, 1) & Right$(S, 1)) = S Then Main = 1
End Function
