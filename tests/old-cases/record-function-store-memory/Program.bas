'Strings and Variants stored into a Function's record a million times: what the stores leave there is given
'back with the record.
Type TS
  S As String
  V As Variant
  L As Long
End Type
Dim Total As Long
Function MakeT(ByVal N As Long) As TS
  MakeT.L = N
  Total = Total + 1
End Function
Function Main() As Long
  Dim N As Long
  For N = 1 To 1000000
    MakeT(N).S = String$(100, "s")
    MakeT(N).V = String$(100, "v")
  Next N
  If (Total <> 2000000) Then Main = 2
End Function
