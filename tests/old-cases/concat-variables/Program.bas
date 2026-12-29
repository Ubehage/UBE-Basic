Function Main() As Long
  Dim S As String
  Dim T As String
  Dim U As String
  S = "ab"
  T = "cd"
  U = S & T & S
  If U = "abcdab" And S = "ab" And T = "cd" Then Main = 1
End Function
