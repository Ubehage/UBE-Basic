Type TS
  S As String
End Type

Private G As TS
Private R(1) As TS

Function ChangeG() As String
  G.S = "yyyyyyyyyyyyyyyyyyyyyyyyyyyyyyyyy"
  ChangeG = "c"
End Function

Function ChangeR() As String
  R(1).S = "zzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzz"
  ChangeR = "c"
End Function

Function Main() As Long
  Dim X As String
  G.S = "ab"
  X = G.S & ChangeG()
  If X = "abc" Then Main = 1
  R(1).S = "ab"
  X = R(1).S & ChangeR()
  If X = "abc" Then Main = Main + 2
End Function
