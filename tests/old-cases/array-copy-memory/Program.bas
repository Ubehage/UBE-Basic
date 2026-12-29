Function Main() As Long
  Dim A() As String
  Dim B() As String
  Dim C() As Long
  Dim D() As Long
  Dim N As Long
  Dim Total As Long
  ReDim A(0 To 2)
  A(0) = String$(20, "x"): A(2) = "y"
  ReDim C(1 To 100)
  For N = 1 To 1000000
    B = A
    D = C
    Total = Total + Len(B(0)) + UBound(D)
  Next N
  If (Total = 120000000) Then Main = 1
End Function
