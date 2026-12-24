Function Work(ByVal N As Long) As Long
  Dim A() As Long
  ReDim A(1 To 10000)
  A(N Mod 10000 + 1) = N
  If N Mod 1000 = 0 Then Err.Raise 5
  Work = A(N Mod 10000 + 1)
End Function

Function Main() As Long
  On Error Resume Next
  Dim I As Long
  Dim T As LongLong
  Dim B() As Long
  For I = 1 To 100000
    T = T + Work(I)
    ReDim B(1 To 10000)
    ReDim Preserve B(1 To 20000)
  Next I
  If T > 0 Then Main = 1
End Function
