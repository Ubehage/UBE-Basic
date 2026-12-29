Type TS
  S As String
End Type

Function Main() As Long
  Dim R(1) As TS
  R(1).S = "8"
  Main = R(1).S
End Function
