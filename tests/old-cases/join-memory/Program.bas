Function Main() As Long
  Dim A(1 To 3) As String
  Dim N As Long
  Dim Total As Long
  A(1) = String$(10, "x"): A(3) = "y"
  For N = 1 To 1000000
    Total = Total + Len(Join(A, "-" & "-"))
  Next N
  If (Total = 15000000) Then Main = 1
End Function
