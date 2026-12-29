Type TS
  S As String
End Type

Sub SetS(R As TS)
  R.S = "set"
End Sub

Sub Bump(S As String)
  S = S & "!"
End Sub

Sub Replace(R As TS, Other As TS)
  R = Other
End Sub

Function Main() As Long
  Dim X As TS, Y As TS
  Dim R(2) As TS
  SetS X
  SetS R(2)
  If X.S = "set" And R(2).S = "set" Then Main = 1
  Bump X.S
  Bump R(2).S
  If X.S = "set!" And R(2).S = "set!" Then Main = Main + 2
  Y.S = "y"
  Replace X, Y
  Y.S = "later"
  If X.S = "y" Then Main = Main + 4
  Replace R(0), R(0)
  Replace X, X
  If X.S = "y" Then Main = Main + 8
End Function
