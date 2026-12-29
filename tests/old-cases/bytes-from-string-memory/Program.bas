Function Main() As Long
  Dim B() As Byte
  Dim N As Long
  Dim Total As Long
  For N = 1 To 1000000
    B = String$(20, "x") & "y"
    Total = Total + UBound(B)
  Next N
  If (Total = 41000000) Then Main = 1
End Function
