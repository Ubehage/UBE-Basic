Type TS
  S As String
  L As Long
End Type

Function MakeS(ByVal T As String) As TS
  MakeS.S = T
  MakeS.L = 7
End Function

Function Main() As Long
  Dim R(2) As TS
  R(1) = MakeS("made")
  If R(1).S = "made" And R(1).L = 7 Then Main = 1
  If MakeS("direct").S = "direct" Then Main = Main + 2
  With MakeS("with")
    If .S = "with" And Len(.S) = 4 Then Main = Main + 4
  End With
  If Len(MakeS("abc").S & MakeS("de").S) = 5 Then Main = Main + 8
End Function
