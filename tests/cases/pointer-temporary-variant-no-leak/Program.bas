Option Explicit
Function FV() As Variant
  FV = String$(200, "v")
End Function
Function Peek2(ByVal P As LongPtr) As Long
  Peek2 = PeekInteger(P)
End Function
Function One() As Long
  One = Peek2(VarPtr(FV()))
End Function
Function Main() As Long
  Dim I As Long, C As Long, V As Variant
  V = String$(100, "w")
  For I = 1 To 300000
    C = C + Peek2(VarPtr(FV()))
    C = C + One()
    C = C + Peek2(VarPtr(V & V)) * 0
  Next I
  If (C = 300000 * 16) Then Main = 1
End Function
