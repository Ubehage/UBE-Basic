Function Main() As Long
  Dim N As Long
  Dim S As String
  Dim Total As Long
  S = String$(20, "x")
  For N = 1 To 1000000
    Total = Total + StrComp(S & "a", String$(20, "x") & "b")
  Next N
  If (Total = -1000000) Then Main = 1
End Function
