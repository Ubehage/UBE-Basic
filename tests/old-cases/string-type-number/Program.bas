Type TS
  S As String
End Type

Function Main() As Long
  Dim X As TS
  X.S = 5
  If X.S = "5" Then Main = 1
End Function
