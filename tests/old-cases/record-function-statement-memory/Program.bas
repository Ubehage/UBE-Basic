'A Function that returns a record with a String and a Variant, called as a statement a million times: what
'each record holds is given back.
Type TS
  S As String
  V As Variant
  L As Long
End Type
Dim Total As Long
Function MakeT(ByVal N As Long) As TS
  MakeT.S = String$(100, "s")
  MakeT.V = String$(100, "v")
  MakeT.L = N
  Total = Total + 1
End Function
Function Main() As Long
  Dim N As Long
  For N = 1 To 1000000
    MakeT N
    Call MakeT(N)
  Next N
  If (Total <> 2000000) Then Main = 2
End Function
