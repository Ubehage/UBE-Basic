
Private Type Pair
  Name As String
  Value As Long
End Type

Private Function Words(ByVal N As Long) As String()
  Dim T() As String
  Dim I As Long
  ReDim T(0 To (N Mod 4))
  For I = 0 To UBound(T)
    T(I) = String$(20, "w") & CStr(I)
  Next I
  Words = T
End Function

Private Function Grown(ByVal N As Long) As String()
  Dim T(0 To 1) As String
  T(0) = String$(10 + (N Mod 7), "g")
  Grown = T
  ReDim Preserve Grown(0 To 2)
End Function

Private Function Raises(ByVal N As Long) As String()
  Dim T(0 To 2) As String
  T(0) = String$(30, "x")
  Raises = T
  If (N Mod 2) = 0 Then Err.Raise 5
End Function

Private Function Pairs(ByVal N As Long) As Pair()
  Dim T() As Pair
  ReDim T(1 To 2)
  T(1).Name = String$(15, "p") & CStr(N)
  T(2).Value = N
  Pairs = T
End Function

Function Main() As Long
  Dim N As Long
  Dim Total As Long
  Dim S() As String
  Dim P() As Pair

  On Error Resume Next
  For N = 1 To 300000
    S = Words(N)
    Total = Total + UBound(S) + Len(S(0))
    Words N
    S = Grown(N)
    Total = Total + Len(S(0)) + UBound(S)
    S = Raises(N)
    Total = Total + Len(S(0)) + Err.Number
    Err.Clear
    P = Pairs(N)
    Total = Total + Len(P(1).Name) - P(2).Value + N
  Next N
  If (Total = 24638894) Then Main = 1
End Function
