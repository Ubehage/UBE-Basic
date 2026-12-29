Option Explicit

Private Function Count(ByVal N As Long) As Long
  Dim A() As String
  Dim V As Variant
  Dim T As String
  Dim Total As Long

  On Error Resume Next
  T = String$(N Mod 9, "a") & "," & CStr(N) & ",," & String$(30, "z")
  A = Split(T, ",")
  Total = UBound(A) + Len(A(N Mod 4))
  A = Split(T, ",", (N Mod 3))
  Total = Total + UBound(A) + 1
  Total = Total + Len(Split(T, ",")(N Mod 6)) + Err.Number
  Err.Clear
  A = Split(T, ",", -2)
  Total = Total + Err.Number + UBound(A)
  Err.Clear
  V = Null
  A = Split(T, V)
  Total = Total + Err.Number + UBound(A)
  Err.Clear
  Total = Total + UBound(Split(T)) + Len(Join(Split(T, "z"), "-"))
  Count = Total
End Function

Function Main() As Long
  Dim N As Long
  Dim Total As Long

  For N = 1 To 300000
    Total = Total + Count(N)
  Next N
  If (Total = 48592597) Then Main = 1
End Function
