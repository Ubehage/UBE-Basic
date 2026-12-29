Type TS
  S As String
  L As Long
End Type

Function Main() As Long
  Dim R(2) As TS
  Dim I As Long
  R(1).S = "made"
  R(0) = R(1)
  R(1).S = "q"
  If R(0).S = "made" And R(1).S = "q" Then Main = 1
  R(1) = R(1)
  I = 1
  R(I) = R(I)
  If R(1).S = "q" Then Main = Main + 2
  Select Case R(0).S
    Case R(1).S
      Main = 99
    Case "made"
      Main = Main + 4
  End Select
End Function
