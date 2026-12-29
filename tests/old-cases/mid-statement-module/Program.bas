Private G As String

Function Main() As Long
  G = "abc"
  Mid$(G, AscW("a") - 95) = "Z"
  If G = "aZc" Then Main = 1
End Function
