Function Big(ByVal N As Long) As Long()
  ReDim Big(1 To 2000000)
End Function

Function Last(ByVal N As Long) As Long()
  Dim T() As Long
  ReDim T(1 To 2000000)
  T(2000000) = N
  Last = T
End Function

Function Main() As Long
  Dim A() As Long
  Dim N As Long
  Dim Total As Long
  For N = 1 To 50
    A = Big(N)
    Total = Total + UBound(A)
    A = Last(N)
    Total = Total + A(2000000)
    Big N
  Next N
  If (Total = 100001275) Then Main = 1
End Function
