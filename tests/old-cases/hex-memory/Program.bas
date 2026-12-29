Function Main() As Long
  Dim N As Long
  Dim Total As Long
  For N = 1 To 1000000
    Total = Total + Len(Hex$(N))
  Next N
  If (Total = 4930100) Then Main = 1
End Function
