Option Explicit
Type TR
  A As Long
  S As String
End Type
Function MkR() As TR
  MkR.A = 55: MkR.S = String$(200, "r")
End Function
Function Peek4(ByVal P As LongPtr) As Long
  Peek4 = PeekLong(P)
End Function
Function One() As Long
  One = Peek4(VarPtr(MkR()))
End Function
Function Main() As Long
  Dim I As Long, C As Long
  For I = 1 To 300000
    C = C + Peek4(VarPtr(MkR()))
    C = C + One()
  Next I
  If (C = 300000 * 110) Then Main = 1
End Function
