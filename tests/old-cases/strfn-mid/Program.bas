Function Main() As Long
  Dim S As String
  S = "abcdef"
  If Mid$(S, 2, 3) = "bcd" And Mid$(S, 5) = "ef" And Mid(S, 1, 1) = "a" And Mid$(S, 7) = "" And Mid$(S, 2, 100) = "bcdef" And Mid$(S, 3, 0) = "" Then Main = 1
End Function
