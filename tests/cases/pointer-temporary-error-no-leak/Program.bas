Option Explicit
Type TR
  A As Long
  S As String
End Type
Function MkR() As TR
  MkR.A = 55: MkR.S = String$(200, "r")
End Function
Function FV() As Variant
  FV = String$(200, "v")
End Function
Function Two(ByVal P As LongPtr, ByVal Q As Long) As Long
  Two = 1
End Function
Function Main() As Long
  Dim I As Long, C As Long, Z As Long
  On Error Resume Next
  For I = 1 To 300000
    C = C + Two(VarPtr(FV()), 1 \ Z)
    C = C + Two(VarPtr(MkR()), 1 \ Z)
  Next I
  If (Err.Number = 11) Then Main = 1
End Function
