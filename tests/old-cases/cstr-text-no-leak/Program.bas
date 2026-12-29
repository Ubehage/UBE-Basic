Function Main() As Long
  Dim N As Long
  Dim Total As Long
  Dim S As String
  S = String$(100, "s")
  For N = 1 To 1000000
    Total = Total + Len(CStr(S & "x")) + Len(CStr(N Mod 2 = 0))
  Next N
  If (Total = 105500000) Then Main = 1
End Function
