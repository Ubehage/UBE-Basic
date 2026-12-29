Function Main() As Long
  Dim N As Long
  Dim Total As Long
  For N = 1 To 1000000
    Total = Total + InStr(1, String$(20, "x") & "y", "x" & "y")
  Next N
  If (Total = 20000000) Then Main = 1
End Function
