Type TS
  B As Byte
  S As String
End Type

Type TN
  Inner As TS
  Many(2) As TS
  Names(1) As String
End Type

Private Count As Long

Sub Fill()
  Dim X As TS
  Dim N As TN
  Dim R(1 To 3) As TN
  X.S = String$(500, "x")
  N.Inner = X
  N.Many(2).S = X.S & X.S
  N.Names(1) = N.Many(2).S
  R(2) = N
  R(3).Many(0) = R(2).Many(2)
  If Len(R(3).Many(0).S) = 1000 Then Count = Count + 1
End Sub

Function Main() As Long
  Dim I As Long
  For I = 1 To 500000
    Fill
  Next I
  If Count = 500000 Then Main = 1
End Function
