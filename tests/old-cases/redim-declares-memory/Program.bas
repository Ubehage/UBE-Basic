'Arrays that ReDim declares, of Strings, Variants and records with Strings, made two hundred thousand times:
'each is given back when its procedure ends.
Type TS
  S As String
  V As Variant
End Type
Dim Total As Long
Sub Fill(ByVal N As Long)
  ReDim S(9) As String
  ReDim V(9)
  ReDim R(9) As TS
  Dim I As Long
  For I = 0 To 9
    S(I) = String$(100, "s")
    V(I) = String$(100, "v")
    R(I).S = String$(100, "r")
    R(I).V = String$(100, "w")
  Next I
  Total = Total + UBound(S) + UBound(V) + UBound(R)
End Sub
Function Main() As Long
  Dim N As Long
  For N = 1 To 200000
    Fill N
  Next N
  If (Total <> 5400000) Then Main = 2
End Function
