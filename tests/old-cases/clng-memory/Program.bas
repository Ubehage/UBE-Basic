Function Main() As Long
  Dim N As Long
  Dim Total As LongLong
  For N = 1 To 1000000
    Total = Total + CLng(CStr(N) & "")
  Next N
  If (Total = 500000500000) Then Main = 1
End Function
