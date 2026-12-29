Function Main() As Long
  Dim N As Long
  Dim Total As Long
  For N = 1 To 1000000
    Total = Total + Len(CStr(N))
  Next N
  If (Total = 5888896) Then Main = 1
End Function
