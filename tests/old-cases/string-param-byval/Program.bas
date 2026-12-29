Private Seen As Long

Sub ChangeByVal(ByVal A As String)
  A = A & "!"
  If A = "s!" Then Seen = Seen + 1
End Sub

Function Main() As Long
  Dim S As String
  S = "s"
  ChangeByVal S
  If S = "s" Then Main = Main + 1
  ChangeByVal (S)
  Call ChangeByVal(S)
  ChangeByVal "s"
  Main = Main + Seen
End Function
