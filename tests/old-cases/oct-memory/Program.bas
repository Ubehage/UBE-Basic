Function Main() As Long
  Dim N As Long
  Dim Total As Long
  Dim V As Variant
  For N = 1 To 1000000
    V = N
    Total = Total + Len(Oct$(N)) + Len(Oct(V))
  Next N
  If (Total = 13400828) Then Main = 1
End Function
