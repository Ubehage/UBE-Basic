Function Main() As Long
  Dim N As Long
  Dim Total As Long
  Err.Number = 6
  For N = 1 To 1000000
    Total = Total + Len(Err.Description)
  Next N
  If (Total = 8000000) Then Main = 1
End Function
