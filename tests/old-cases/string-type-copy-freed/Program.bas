Type TS
  S As String
  Names(3) As String
End Type

Function Main() As Long
  Dim X As TS, Y As TS
  Dim R(1) As TS
  Dim I As Long
  X.S = String$(1000, "x")
  X.Names(3) = X.S
  For I = 1 To 1000000
    Y = X
    R(I Mod 2) = Y
    Y.Names(0) = Y.S
  Next I
  If Len(R(0).Names(3)) = 1000 And Len(Y.Names(0)) = 1000 Then Main = 1
End Function
