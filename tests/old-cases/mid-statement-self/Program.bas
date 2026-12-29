Function Main() As Long
  Dim S As String
  Dim T As String
  S = "abcdef"
  Mid$(S, 2, 3) = Mid$(S, 1, 3)
  T = "abcdef"
  Mid$(T, 2) = T
  If S = "aabcef" And T = "aabcde" Then Main = 1
End Function
