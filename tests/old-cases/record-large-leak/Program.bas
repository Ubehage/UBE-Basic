Type Big
  Name As String
  Values(1 To 25000) As Long
End Type

Type Huge
  Name As String
  Values(1 To 250000) As Long
End Type

Function Make(ByVal Start As Long) As Huge
  Make.Name = String$(1000, "m")
  Make.Values(1) = Start
End Function

Function Depth(ByVal Level As Long) As Long
  Dim R As Big
  R.Name = String$(1000, "d")
  R.Values(1) = Level
  If Level < 40 Then Depth = Depth(Level + 1)
  Depth = Depth + R.Values(1)
End Function

Function Main() As Long
  Dim I As Long
  Dim H As Huge
  Dim Sum As Double
  For I = 1 To 3000
    Sum = Sum + Depth(1)
  Next I
  For I = 1 To 2000
    H = Make(I)
    Sum = Sum + Make(I).Values(1) + H.Values(1)
  Next I
  If Sum = 3000# * 820# + 2# * 2001000# Then Main = 1
End Function
