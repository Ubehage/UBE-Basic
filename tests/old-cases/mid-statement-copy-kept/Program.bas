Function Main() As Long
  Dim S As String
  Dim T As String
  S = "abcdef"
  T = S
  Mid$(S, 1) = "Q"
  If (S & "/" & T) = "Qbcdef/abcdef" Then Main = 1
End Function
