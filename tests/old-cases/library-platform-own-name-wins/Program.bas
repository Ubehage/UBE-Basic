Function PlatformCopy(ByVal A As Long) As Long
  PlatformCopy = A * 2
End Function

Function Main() As Long
  Dim S As String
  S = "ab" & "cd"
  If PlatformCopy(4) = 8 And S = "abcd" And Mid$(S, 2, 2) = "bc" Then Main = 1
End Function
