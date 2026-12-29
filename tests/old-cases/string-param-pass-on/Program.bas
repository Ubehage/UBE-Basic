Private Seen As Long

Sub Inner(S As String)
  S = S & "i"
End Sub

Sub Outer(S As String)
  Inner S
End Sub

Sub OuterByVal(ByVal S As String)
  Inner S
  If S = "vi" Then Seen = Seen + 1
End Sub

Function Main() As Long
  Dim S As String
  S = "o"
  Outer S
  If S = "oi" Then Main = Main + 2
  S = "v"
  OuterByVal S
  If S = "v" Then Main = Main + 4
  Main = Main + Seen
End Function
