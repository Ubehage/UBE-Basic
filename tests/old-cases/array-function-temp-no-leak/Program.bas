Private Function Words(ByVal N As Long) As String()
  Dim T() As String
  Dim I As Long
  ReDim T(0 To (N Mod 4))
  For I = 0 To UBound(T)
    T(I) = String$(20, "w") & CStr(I)
  Next I
  Words = T
End Function

Private Function Numbers(ByVal N As Long) As Long()
  Dim T() As Long
  Dim I As Long
  ReDim T(1 To 50)
  For I = 1 To 50
    T(I) = I + N
  Next I
  If (N Mod 5) = 0 Then Err.Raise 5
  Numbers = T
End Function

Private Function Sum(A() As Long) As Long
  Dim I As Long
  For I = LBound(A) To UBound(A)
    Sum = Sum + (A(I) Mod 10)
  Next I
End Function

Private Function Count(ByVal N As Long) As Long
  Dim S As String
  Dim Total As Long

  On Error Resume Next
  S = Words(N)((N Mod 7) \ 2)
  Total = Total + Len(S) + Err.Number
  Err.Clear
  Total = Total + (Numbers(N)(N Mod 60) Mod 7) + Err.Number
  Err.Clear
  Total = Total + UBound(Words(N)) + Sum(Numbers(N + 1)) + Err.Number
  Err.Clear
  Words N
  Count = Total
End Function

Function Main() As Long
  Dim N As Long
  Dim Total As Long
  For N = 1 To 300000
    Total = Total + Count(N)
  Next N
  If (Total = 60102852) Then Main = 1
End Function
