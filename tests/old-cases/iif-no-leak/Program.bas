Function Main() As Long
  Dim N As Long
  Dim Total As Long
  Dim S As String
  Dim V As Variant
  For N = 1 To 1000000
    S = IIf(N Mod 2 = 0, String$(20, "e"), "odd")
    V = IIf(N Mod 3 = 0, S, N)
    Total = Total + Len(S) + Len(V)
  Next N
  If (Total = 19259254) Then Main = 1
End Function
